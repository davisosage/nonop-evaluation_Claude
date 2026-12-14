import json,sys
for d in sys.argv[1:]:
    z=json.load(open(d+'/tc_zones.json'))['zones']; print('==',d)
    for v in z:
        o,g=v['oil'],v['gas']; L=v['lateral']
        print(f"  {v['name']:<11} n={v['wells']:>3} {v['radius']:<6} mo={v['months_in_mean']:>2} low={v['low_confidence']} oilEUR={o['eur']/1e3:6.0f}k b={o['b']:.2f}{'*' if o.get('b_pinned') else ''} gasEUR={g['eur']/1e6:5.2f}MM b={g['b']:.2f}{'*' if g.get('b_pinned') else ''} @{L['model_lateral']:.0f}ft  {('borrowed' if 'b_source' in o else '')}")
