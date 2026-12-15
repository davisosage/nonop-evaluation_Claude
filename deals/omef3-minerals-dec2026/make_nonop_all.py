import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_nonop import build
import nonop_subjects as N
D = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
for key, dd, S in (("parsnip", "huett-parsnip", N.PARSNIP), ("mountainview", "steinbock-mountain-view", N.MOUNTAINVIEW), ("ruh", "omef2-ruh-state", N.RUH),
                   ("acacia", "omef2-acacia", N.ACACIA), ("blacktip", "beckman-blacktip", N.BLACKTIP)):
    if len(sys.argv) > 1 and key not in sys.argv[1:]: continue
    print("==", dd); build(os.path.join(D, dd), key, {a: v[:6] for a, v in S.items()})
