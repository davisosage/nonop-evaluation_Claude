import re,glob,json,itertools,sys
src=sys.argv[1] if len(sys.argv)>1 else 'u'
MAP=str.maketrans({'$':'5','§':'5','O':'0','o':'0','S':'5','B':'8','g':'9','e':'8','I':'1','l':'1','|':'1','£':'1','{':'1','A':'4','T':'7','Z':'2','z':'2','G':'6'})
TAX={'AV','CV','SV'}
def fixcode(t):
    u=t.upper().replace('$','S').replace('¢','C').replace('8V','SV').replace('5V','SV').replace('0V','CV')
    if u in ('AV','AV.','AY','AW'): return 'AV'
    if u in ('SV','SY','VV','S8V','SSV'): return 'SV'
    if u in ('CV','CVV','OV'): return 'CV'
    return None
def norm_line(s):
    s=s.replace(',','')
    s=re.sub(r'(\d)\.\s+(\d\d)\b',r'\1.\2',s); s=re.sub(r'(\d)\s+\.(\d\d)\b',r'\1.\2',s); s=re.sub(r'(\d)\.\.(\d\d)',r'\1.\2',s)
    return s
def cands(t):
    neg=bool(re.match(r'^[-~=_]',t)) or t.endswith('-')
    core=re.sub(r'^[-~=_+»«*“"\']+','',t).rstrip('-.').translate(MAP)
    core=re.sub(r'[^\d.]','',core)
    m=re.match(r'^(\d*)\.(\d\d)$',core)
    if not m: return []
    base=m.group(1)+'.'+m.group(2)
    out={base}
    pos=[i for i,c in enumerate(base) if c in '41385']
    sw={'4':'1','1':'4','3':'8','8':'3','5':'6'}
    for k in (1,2):
        for comb in itertools.combinations(pos,k):
            b=list(base)
            for i in comb: b[i]=sw[b[i]]
            out.add(''.join(b))
    for b in list(out):
        if b[0]=='4' and len(b)>4: out.add(b[1:])
    vals=[]
    for b in out:
        try: v=float(b)
        except: continue
        vals.append((0 if b==base else 1,v))
    return [( p, -v if neg else v) for p,v in vals], neg
rows=[];fails=[];well=None;pt_last=None
for f in sorted(glob.glob(f'{src}-*.txt')):
    pg=int(re.search(r'-(\d+)',f).group(1))
    for ln in open(f):
        if 'PROPERTY' in ln and 'TOTAL' not in ln:
            m=re.search(r'([A-Z]+ \S+)\s+PROPERTY',ln.replace('O1H','01H')); well=m.group(1) if m else ln[:20]
            well=re.sub(r'[Oo]','0',well.split()[1]); well='GLACIER '+well.replace('2511','3511') if 'CEDAR' not in ln else 'CEDAR'
            continue
        m=re.match(r'\s*([0O]\d)\s*/\s*(\d\d)\s+(\S+)\s+(.*)',ln)
        if not m or well in (None,'CEDAR'): continue
        mo=f"20{m.group(2)}-{m.group(1).replace('O','0')}"
        ptr=m.group(3)
        toks=norm_line(m.group(4)).split()
        ci=next((i for i,t in enumerate(toks) if fixcode(t)),None)
        if ci is None: fails.append((pg,'nocode',ln.strip()));continue
        tc=fixcode(toks[ci]); pre=toks[:ci]; post=toks[ci+1:]
        ded=None;dcode=None
        if len(post)>=2 and re.match(r'^[A-Za-z0-9]{1,3}$',post[1]) and not re.match(r'^\d+$',post[1]) or (len(post)>=2 and post[1] in ('15','14','5S','75','2W','2¥')):
            dcode=post[1]; ded=post[0]; post=post[2:]
        rows.append(dict(pg=pg,well=well,month=mo,ptr=ptr,tc=tc,pre=pre,ded=ded,dcode=dcode,post=post,raw=ln.strip()))
# product code fix
PT={'10','22','32','33','41','70'}
def fixpt(p):
    p2=p.translate(MAP).replace('a','4').replace('t','1').replace('i','1').replace('y','1').replace('°','0')
    p2=re.sub(r'[^\d]','',p2)
    m={'44':'41','414':'41','411':'41','4':'41','40':'10','410':'10','16':'10','19':'10','79':'70','7':'70','23':'22','1':'10','0':'10'}
    if p2 in PT: return p2
    return m.get(p2,p2)
out=[];bad=[]
def solve(r):
    # returns dict qty,value,tax,ded,net,price
    pre=[cands(t) for t in r['pre']]
    pre=[c for c in pre if c and c[0]]
    post=[cands(t) for t in r['post']]
    post=[c for c in post if c and c[0]]
    dedc=cands(r['ded']) if r['ded'] else ([(0,0.0)],False)
    if not dedc or not dedc[0]: return None
    if len(pre)==3:
        q,v,t=pre
        if not post: return None
        net=post[0]; price=post[1] if len(post)>1 else None
        best=None
        for pq,qq in q[0]:
          for pv,vv in v[0]:
            for pt,tt in t[0]:
              for pd,dd in dedc[0]:
                for pn,nn in net[0]:
                  if abs(vv-tt-abs(dd)-nn)>0.015: continue
                  pen=pq+pv+pt+pd+pn
                  if price:
                    ok=False
                    for pp,prv in price[0]:
                      if qq and abs(vv-qq*prv)<=abs(qq)*0.0051+0.02: ok=True; pen2=pp;break
                    if not ok: continue
                    pen+=pen2
                  rate=tt/vv if vv else 0
                  if vv and not (0.045<rate<0.075): pen+=3
                  if best is None or pen<best[0]: best=(pen,dict(qty=qq,value=vv,tax=tt,ded=abs(dd),net=nn))
        return best[1] if best else None
    if len(pre)==1:
        t=pre[0]; 
        if not post: return None
        net=post[0]; best=None
        for pt_,tt in t[0]:
          for pd,dd in dedc[0]:
            for pn,nn in net[0]:
              if r['tc'] in ('SV','CV') and r['ded'] is None:
                  if abs(abs(tt)-abs(nn))>0.015: continue
                  val=(pt_+pn, dict(qty=0,value=0,tax=tt,ded=0,net=nn))
              else:
                  # deduct line: net = -(ded) - tax  (tax negative credit)
                  if abs(-abs(dd)-tt-nn)>0.015: continue
                  val=(pt_+pd+pn, dict(qty=0,value=0,tax=tt,ded=abs(dd),net=nn))
              if best is None or val[0]<best[0]: best=val
        return best[1] if best else None
    return None
for r in rows:
    s=solve(r)
    r['pt']=fixpt(r['ptr'])
    if s is None: bad.append(r); continue
    r.update(s); out.append(r)
json.dump(out,open(f'{src}_rows.json','w'));json.dump(rows,open(f'{src}_all.json','w'))
print(len(rows),'rows',len(out),'solved',len(bad),'unsolved',len(fails),'nocode')
for b in bad: print('U',b['pg'],b['raw'])
for f_ in fails: print('F',f_)
