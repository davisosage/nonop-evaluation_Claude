# EOG realized terms from the MEG Fund I statement (check 0006868625, 11/12/2026)

Source: EOG owner statement to MEG Fund I LLC (owner 473631), Glacier 3510-01H / 3511-02H / 3511-03H / 3511-04H
(EOG Niobrara A, ~16,800-17,050 ft, T41N-R74W Sec 35 to T40N-R74W Secs 2 / 11, inside the Denali / Arches DSU; ORRI 0.00027675),
production May-Sep 2026. The statement is a scan: pages were OCR'd (tesseract, two passes) and a line was used only when its
gross columns tie (value - tax - deduct = net, and value = quantity x price). About 60% of lines tie; ratios below are from
those lines (gross 8/8 columns), so they are sample-based, not a full tie-out. Benchmarks: EIA monthly WTI Cushing / Henry
Hub spot (calibration/calibrate.py).

| Item | Statement | Model (Inputs E) | PRB default |
|---|---|---|---|
| Oil price vs WTI | 102.61 / 81.81 / 76.66 / 76.79 / 93.02 vs 102.13 / 84.81 / 80.46 / 83.90 / 97.31: +0.48, -3.00, -3.80, -7.11, -4.29 (avg -3.54) | -3.50 | -3.00 |
| Oil gathering / transport | none deducted (the ORRI bears gas and NGL deducts, so EOG's oil price reads as a lease netback) | 0.00 | 2.50 |
| Residue gas vs HH | 1.49-1.54 / 1.97-2.01 / 2.42-2.45 / 2.61-2.64 / 2.68-2.71 vs 2.94 / 3.15 / 2.89 / 2.78 / 2.95 (avg -0.70) | -0.70 | -0.50 |
| Gas deducts | gathering ZW ~$0.37/Mcf residue, transport T5 ~$0.28, fuel F1 small: 24.7% of residue value (~$0.52/Mcf residue) | in G&P | |
| NGL price | main stream 36.2-40.7% of WTI, second stream 29-37%; sample average $32.26/bbl = ~35% | 35% | 40% |
| NGL deducts | processing PT + P1, NGL transport TN: 34% of NGL value (~$10.97/bbl) | in G&P | |
| NGL yield | 116.5 bbl per MMcf residue; field fuel 8.8% of residue | 92 bbl/MMcf wellhead | 95 |
| Shrink | no Enverus volumes yet for Glacier; wellhead ~ residue + field fuel + plant fuel + NGL x 1.5 Mcf/bbl = 1.267 x residue | 21% | 20% |
| G&P | ($0.52 + 0.1165 x $10.97) per residue Mcf / 1.267 = $1.42 per wellhead Mcf | 1.42 | 0.90 |
| Taxes | oil: ad valorem 6.19% + severance 6.00% + conservation 0.05% = 12.24% of gross; gas and NGL taxed after deducts (~9% / ~8% of gross) | 11.8% | 12.5% |

Glacier gross oil (sales bbl, 8/8): 01H 40,898 / 23,077 / 17,565 / 14,123 / 11,693; 02H 35,219 / 18,876 / 14,723 / 11,317 / 9,252;
03H 34,813 / 19,557 / 14,980 / 11,989 / 9,913; 04H (1,370 lb/ft) 19,978 / 11,890 / 8,894 / 7,244 / 5,966 (May-Sep 2026; May may carry April flowback).
