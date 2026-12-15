"""Subject wells for the undeveloped deals (Enverus headers 2026-12-14 / OMEF III property file). Tuple:
(name, zone, SHL lat, SHL lon, BHL lat, BHL lon, lateral ft)."""
PARSNIP_Z = {1: "Codell", 2: "Niobrara B", 3: "Niobrara C", 4: "Codell", 5: "Niobrara B", 6: "Niobrara C", 7: "Codell", 8: "Niobrara B",
             9: "Niobrara C", 10: "Codell", 11: "Niobrara B"}
PARSNIP_L = {1: 10861, 2: 10855, 3: 11006, 4: 11199, 5: 11317, 6: 11534, 7: 11666, 8: 11916, 9: 12117, 10: 12374, 11: 12564}
PARSNIP = {f"05123533{45 + k}": (f"PARSNIP FED 20-{k}HZ", PARSNIP_Z[k], 40.0351 - 0.00004 * k, -104.8095, 40.0295 - 0.00125 * k, -104.848, PARSNIP_L[k])
           for k in range(1, 12)}
def _mv(k):
    if k <= 6: return "Niobrara A", 14710, -104.8305
    if k <= 11: return "Niobrara C", 15820, -104.941
    if k <= 18: return "Niobrara B", 16450, -104.941
    return "Niobrara C", 10830, -104.923
MOUNTAINVIEW = {f"MV{k:02d}": (f"MOUNTAIN VIEW {k:02d}N", _mv(k)[0], 40.3385, -104.884, 40.3405 - 0.00095 * k, _mv(k)[2], _mv(k)[1]) for k in range(1, 25)}
RUH = {"0512352596": ("RUH STATE 11-12-7 1HC", "Niobrara C", 40.502832, -104.281399, 40.4965149, -104.2440547, 9570),
       "0512352594": ("RUH STATE 11-12-7 2HB (Nio A; on the Nio B curve)", "Niobrara B", 40.502832, -104.281342, 40.4983152, -104.2440174, 9632),
       "0512352592": ("RUH STATE 11-12-7 3HC", "Niobrara C", 40.502831, -104.281284, 40.5001516, -104.2440356, 9605),
       "0512352591": ("RUH STATE 11-12-7 4HB (Nio A; on the Nio B curve)", "Niobrara B", 40.502831, -104.281227, 40.5020741, -104.2440574, 9624),
       "0512352599": ("RUH STATE 11-12-7 5HC (Nio A; on the Nio B curve)", "Niobrara B", 40.50283, -104.281169, 40.5095297, -104.2440557, 9653),
       "0512352588": ("RUH STATE 11-12-7 6HB", "Niobrara C", 40.50283, -104.281112, 40.5076632, -104.2440551, 9551),
       "0512352589": ("RUH STATE 11-12-7 7HC", "Niobrara B", 40.502829, -104.281054, 40.5058099, -104.244098, 9558),
       "0512352593": ("RUH STATE 11-12-7 8HB", "Niobrara C", 40.502829, -104.280997, 40.5039059, -104.2440479, 9596)}
ACACIA = {"0512352632": ("ACACIA 17-14HZ (producing Jun-25)", "Niobrara B", 40.133928, -104.467316, 40.0949904, -104.4564789, 10541),
          "0512352629": ("ACACIA 17-1HZ", "Niobrara C", 40.133968, -104.467946, 40.094937, -104.469511, 10400),
          "0512352626": ("ACACIA 17-2HZ", "Niobrara B", 40.134003, -104.467919, 40.094947, -104.466419, 10543),
          "0512352625": ("ACACIA 17-3HZ (Codell; on the Nio B curve)", "Niobrara B", 40.134039, -104.467892, 40.095094, -104.468212, 10331),
          "0512352633": ("ACACIA 17-4HZ", "Niobrara B", 40.134075, -104.467866, 40.094954, -104.463249, 10583),
          "0512352631": ("ACACIA 17-5HZ", "Niobrara C", 40.134111, -104.467839, 40.094965, -104.460155, 10407),
          "0512352620": ("ACACIA 17-6HZ (Codell; on the Nio B curve)", "Niobrara B", 40.134146, -104.467812, 40.095116, -104.458599, 10336),
          "0512352621": ("ACACIA 17-7HZ (Codell; on the Nio B curve)", "Niobrara B", 40.134182, -104.467786, 40.15266, -104.458311, 10318),
          "0512352624": ("ACACIA 17-8HZ", "Niobrara C", 40.134218, -104.467759, 40.094982, -104.453903, 10133)}
_BZ = ["Niobrara B", "Niobrara C", "Niobrara B", "Niobrara C", "Niobrara B", "Niobrara C", "Niobrara B", "Niobrara C"]
BLACKTIP = {**{f"BT{k + 1}": (f"BLACKTIP {k + 1} (assumed)", z, 40.5880, -104.390 - 0.0028 * k, 40.5465, -104.390 - 0.0028 * k, 15000) for k, z in enumerate(_BZ)},
            **{f"BT4{k + 1}": (f"BLACKTIP 4.0 {k + 1} (assumed)", z, 40.5880, -104.412 - 0.0028 * k, 40.5330, -104.412 - 0.0028 * k, 20000) for k, z in enumerate(_BZ)}}
