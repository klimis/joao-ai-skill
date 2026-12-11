import json,collections,unicodedata
from pathlib import Path
p=json.loads((Path(__file__).parent/'inspection-independent.json').read_text(encoding='utf-8'))
norm=lambda v:unicodedata.normalize('NFKC',str(v)).strip().casefold()
print('framework header',p['base']['sheets']['framework']['rows'][0])
print('countries',p['base']['sheets']['countries']['rows'][:6])
print('export sheet dims',[(k,v['dimensions']) for k,v in p['export']['sheets'].items()])
print('export rows',sum(bool(r[0]) for r in p['export']['sheets']['data']['rows'][2:]))
lookup={norm(r[6]):r[3] for r in p['base']['sheets']['countries']['rows'][1:] if len(r)>6 and r[6]}
source=p['source']['sheets']['in']['rows'][1:]
print('unmapped source names',[r[0] for r in source if norm(r[0]) not in lookup])
print('export formula',[(k,v['formulas']) for k,v in p['export']['sheets'].items() if v['formulas']])
diff=[]
for i,(r,s) in enumerate(zip(p['base']['sheets']['framework']['rows'],p['export']['sheets']['framework']['rows'])):
 if r!=s:diff.append([i+1,[(j+1,a,b) for j,(a,b) in enumerate(zip(r,s)) if a!=b]])
print('framework differences',diff)
print('country codes names',[(r[3],r[6]) for r in p['base']['sheets']['countries']['rows'][1:] if len(r)>6 and r[6]])
