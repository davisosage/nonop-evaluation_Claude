"""Deal definitions for the OMEF III minerals package (Davis's table + OMEF_III_Minerals_Properties.xlsx, 2026-12-14).
Interests: stub decimals first (stub_well_nri.json / statements), then the file's APO_NRI (in percent, /100)."""
PDP = {   # slug: (table row, area, centroid, lease names in the file)
 "nelson-carson":        ("Nelson", "A", (40.100, -104.974), ["NELSON", "CARSON"]),
 "jeff-ford-benelli":    ("Jeff Ford", "E", (40.575, -104.040), ["BENELLI 7-60"]),
 "huett-dittmer":        ("Huett (Dittmer PDP)", "B", (40.008, -104.827), ["DITTMER"]),
 "steinbock-legacy":     ("Steinbock (legacy PDP)", "C", (40.330, -104.845), ["BERNHARDT", "SCHNEIDER HD", "HANSEN O", "HANSEN BC O"]),
 "omef2-barracuda":      ("OMEF II Minerals - Barracuda", "D", (40.530, -104.355), ["BARRACUDA 7-62"]),
 "omef2-cu-downs":       ("OMEF II Minerals - CU Downs Fed (WY)", "WC", (43.188, -105.130), ["CU DOWNS FED"]),
 "omef2-gracie-fee":     ("OMEF II Minerals - Gracie Fee (WY)", "WG", (43.636, -105.375), ["GRACIE FEE", "RILEY FED"]),
 "susan-rand":           ("Susan Rand", "D", (40.500, -104.315), ["WHITETAIL FED 7-62", "WHITETAIL", "WILL", "WILL TRUST", "DUTCH LAKE"]),
 "thermo-lupton":        ("Thermo Lupton", "B", (40.083, -104.800), ["BURGE FED", "CARTER", "FL GREENS FEDERAL", "SPEAK FED", "TEDFORD", "THERMO"]),
 "mueller-triggerfish":  ("Mueller Trust", "D", (40.544, -104.368), ["TRIGGERFISH 7-63"]),
}
NONOP = {
 "huett-parsnip":        ("Huett (Parsnip DUCs)", "B", (40.026, -104.829), ["PARSNIP"]),
 "steinbock-mountain-view": ("Steinbock (Mountain View)", "C", (40.333, -104.890), ["MOUNTAIN VIEW"]),
 "omef2-ruh-state":      ("OMEF II Minerals - Ruh State", "D", (40.503, -104.262), ["RUH STATE 11-12-7"]),
 "omef2-acacia":         ("OMEF II Minerals - Acacia", "F", (40.115, -104.463), ["ACACIA"]),
 "beckman-blacktip":     ("Beckman Johnston (Blacktip)", None, None, ["BLACKTIP", "BLACKTIP 4.0"]),
}
STUB_OVERRIDE = {   # stub decimal where it differs from the file (Civitas / SM / Bison stubs, Jun-Nov 2026)
 "TRIGGERFISH 7-63": 0.00024641, "DUTCH LAKE": 0.00002914, "WILL TRUST": 0.00002914, "WILL TRUST|6-62-10-6462BSB": 0.00011284,
 "WILL": 0.00011719, "WILL|6-62-15-0164B2B": 0.00007813, "WILL|6-62-15-0164C2B": 0.00007813}
