import json,glob,csv,os
H_=os.path.dirname(os.path.abspath(__file__))
def load_prod():
    prod={}
    for f in sorted(glob.glob(os.path.join(H_,'raw','prod*.json'))):
        t=json.load(open(f))[0]['text']
        for r in csv.DictReader(t.split('\n',1)[1].splitlines()):
            if not r.get('ProducingMonth'): continue
            prod.setdefault(r['API_UWI_Unformatted'],{})[r['ProducingMonth'][:7]]=(float(r['LiquidsProd_BBL'] or 0),float(r['GasProd_MCF'] or 0),int(float(r['ProducingDays'] or 0)) if r['ProducingDays'] else None)
    return prod
