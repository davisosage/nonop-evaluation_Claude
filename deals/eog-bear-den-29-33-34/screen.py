import csv,io,json,glob,sys
def rd(f): return list(csv.DictReader(io.StringIO(open(f).read().split("\n",1)[1])))
H={r['API_UWI'].replace('-',''):r for r in rd('offsets_5mi.txt')+rd('parents_1p5mi.txt')}
prod={}
for f in sorted(glob.glob('prod_*.csv')):
  for r in rd(f):
    prod.setdefault(r['API_UWI_Unformatted'],{})[r['ProducingMonth'][:7]]=(float(r['LiquidsProd_BBL'] or 0),float(r['GasProd_MCF'] or 0),float(r['ProducingDays'] or 0))
def ser(a):
  p=prod[a]; ms=sorted(m for m in p if p[m][0]>0)
  first=ms[0]; y,mo=int(first[:4]),int(first[5:]); o=[];g=[]
  while f"{y:04d}-{mo:02d}"<=max(p):
    v=p.get(f"{y:04d}-{mo:02d}",(0,0,0)); o.append(v[0]); g.append(v[1]); mo+=1
    if mo>12: y,mo=y+1,1
  return o,g
B=sum(json.load(open('batches.json')),[])
rows=[]
for a in B:
  r=H[a]; o,g=ser(a); L=float(r['LateralLength_FT']); k=10000/L
  c=lambda s,n: sum(s[:n])*k/1000 if len(s)>=n else None
  rows.append((r['ENVInterval'][:6],r['FirstProdDate'][:7],a,r['WellName'][:26],r['ENVOperator'][:8],int(L),float(r['ProppantIntensity_LBSPerFT'] or 0),float(r['DistanceMi']),len(o),c(o,6),c(o,12),c(o,24),c(g,12),max(o[:4])*k/30.4))
rows.sort()
f=lambda x:'' if x is None else f"{x:6.0f}"
for r in rows: print(f"{r[0]} {r[1]} {r[2]} {r[3]:26s} {r[4]:8s} {r[5]:6d} {r[6]:5.0f} {r[7]:4.1f} {r[8]:3d} {f(r[9])} {f(r[10])} {f(r[11])} g12{f(r[12])} pk{f(r[13])}")
