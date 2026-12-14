import json,csv,io
def hdr(f):
    t=json.load(open(f))[0]['text']; t='\n'.join(l for l in t.split('\n')[1:] if not l.startswith('[trunc'))
    return {r['API_UWI'].replace('-',''):r for r in csv.DictReader(io.StringIO(t))}
def summ(f,rad=5,lo="2020-01",hi="2025-09",pp=0,minlat=5000):
    H=hdr(f); import collections; c=collections.Counter(); c10=collections.Counter(); y=collections.Counter()
    for a,r in H.items():
        d=float(r['DistanceMi']); fp=r['FirstProdDate'][:7]; L=float(r['LateralLength_FT'] or 0); p=float(r['ProppantIntensity_LBSPerFT'] or 0)
        if not fp or fp<lo or fp>hi or L<minlat or p<pp: continue
        if d<=rad: c[r['ENVInterval']]+=1
        c10[r['ENVInterval']]+=1
        if d<=rad: y[(r['ENVInterval'], 'long' if L>12500 else 'std')]+=1
    return c,c10,y
