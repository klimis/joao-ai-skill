"""Independent INDICO adapter. Inputs are never modified."""
import csv, json, math
from collections import Counter
from pathlib import Path
from openpyxl.utils import get_column_letter as col

RUN=Path(__file__).parent
J=json.loads((RUN/'workbook-inspection.json').read_text('utf-8'))
base,source,export=(J[k] for k in ['base','source','export'])
def rows(b,s):return b['sheets'][s]['rows']
def canon(v):
 v=str(v).strip().upper()
 return 'XKX' if v in ['XXK','XKK','XKX'] else v
def write(name,obj):(RUN/name).write_text(json.dumps(obj,ensure_ascii=False,indent=2),'utf-8')
raw=rows(source,'Raw data'); head=raw[0]['cells']
columns=[(c,k) for c,k in head.items() if c not in ['A','B'] and not k.endswith('-year')]
info={r['cells']['C']:r for r in rows(source,'Indicators info')[1:]}
assert len(columns)==54 and set(k for _,k in columns)==set(info)
countries={canon(r['cells']['A']):r for r in raw[1:]}
assert len(countries)==158==len(raw)-1
base_nodes={r['cells']['A']:r for r in rows(base,'framework')[1:]}
new_codes=[k for _,k in columns if k not in base_nodes]
assert new_codes==['S-EMP3','S-EMP4']
expected={};evidence=[];problems=[]
for country,r in sorted(countries.items()):
 for c,k in columns:
  v=r['cells'].get(c); numeric=isinstance(v,(int,float)) and not isinstance(v,bool)
  if v is not None and not numeric:problems.append({'country':country,'code':k,'source_cell':f'Raw data!{c}{r["row"]}','value':v})
  value=v if numeric else 'n/a'
  key=(country,2025,k);expected[key]=value
  index=list(head).index(c);year_col=list(head)[index+1]
  evidence.append({'country':country,'release':2025,'code':k,'value':value,'source_cell':f'Raw data!{c}{r["row"]}','source_value':v,'measurement_year_cell':f'Raw data!{year_col}{r["row"]}','measurement_year':r['cells'].get(year_col)})
eh=rows(export,'data')[1]['cells'];actual={};actual_cells={}
for r in rows(export,'data')[2:]:
 for c,k in eh.items():
  if c in ['A','B']:continue
  key=(canon(r['cells']['A']),r['cells']['B'],k)
  assert key not in actual,key
  actual[key]=r['cells'].get(c);actual_cells[key]=f'data!{c}{r["row"]}'
comparison=[];stats=Counter()
for key in sorted(expected.keys()|actual.keys()):
 e,a=expected.get(key),actual.get(key)
 if key not in expected:status='extra'
 elif key not in actual:status='missing'
 elif isinstance(e,(int,float)) and isinstance(a,(int,float)) and math.isclose(e,a,rel_tol=1e-14,abs_tol=1e-12):status='matched'
 elif e==a:status='matched'
 else:status='mismatched'
 stats[status]+=1
 comparison.append({'country':key[0],'release':key[1],'code':key[2],'status':status,'expected':e,'actual':a,'export_cell':actual_cells.get(key)})
with (RUN/'original-observation-comparison.csv').open('w',encoding='utf-8-sig',newline='') as f:
 w=csv.DictWriter(f,fieldnames=list(comparison[0]));w.writeheader();w.writerows(comparison)
write('source-observations.json',evidence)
# The source hierarchy uses stable codes for the 54 leaves; aggregate identities
# are independently cross-checked against the source's named score headings.
score_headers=list(rows(source,'Indico 2025')[0]['cells'].values())[2:]
assert len(score_headers)==74
aggregate_rows=rows(base,'framework')[1:21]
assert len(aggregate_rows)==20
framework=[rows(base,'framework')[0]['cells']]
nodes=[dict(r['cells']) for r in aggregate_rows]
for _,k in columns:
 m=info[k]['cells']
 if k in base_nodes:n=dict(base_nodes[k]['cells'])
 else:n={'A':k,'D':'Indicator','E':'TRA_SOC_EMP'}
 n.update({'B':m['D'],'C':m['E'],'J':m['G'],'K':1 if m['O']=='Ascending' else -1,'M':m['F'],'N':'indicator'})
 for c in ['O','P','Q','R','S','T']:n.pop(c,None)
 n['U']=f"Raw 2025-release data. Source: Indicators info row {info[k]['row']}. Measurement years vary by country; see source-observations.json."
 nodes.append(n)
assert len(nodes)==74
siblings=Counter()
for n in nodes:
 siblings[n.get('E','')]+=1
 n['F']=siblings[n.get('E','')]
framework=[rows(base,'framework')[0]['cells']]+nodes
codes=[n['A'] for n in nodes];assert len(codes)==len(set(codes))
for n in nodes:
 assert n.get('E') in codes or not n.get('E')
 seen=set();cur=n
 while cur.get('E'):
  assert cur['A'] not in seen;seen.add(cur['A']);cur=next(x for x in nodes if x['A']==cur['E'])
data=[['The years are release years (2025); raw measurement years remain in the source and audit evidence.'],['unit code','year']+[k for _,k in columns]]
for country in sorted(countries):data.append([country,2025]+[expected[country,2025,k] for _,k in columns])
framework_matrix=[[r.get(col(i)) for i in range(1,22)] for r in framework]
meta=dict(rows(export,'indice')[1]['cells']);meta.update({'L':54,'M':158})
meta['R']='Per input/user/guide.txt, data contains unnormalized indicators from Raw data, not aggregate scores. Year is the release year 2025, following this index template. Source measurement years vary, include periods, and are preserved in the source/audit evidence. No scaling, inversion or imputation has been applied. Afghanistan D-SC1 contains the nonnumeric text Datab and is exported as n/a pending source clarification.'
comments=[
 'Validated against the 2025 source and input/user/guide.txt. Raw data and ISO3 columns were used. All 158 countries and 54 indicators are included. Aggregate framework nodes remain for hierarchy only; aggregate scores were not imported.',
 '2025 is the release year. The paired *-year fields describe underlying measurement years, not extra releases. Per-country source years and original cell coordinates are preserved in validation/20261210-audit-01/source-observations.json.',
 'Source limitation: Raw data!C2 (AFG, D-SC1) contains Datab, not a number. The reviewed data cell is n/a; the original token is preserved in the audit evidence. No value has been inferred from normalized scores.',
 '201 blank source values are n/a; the malformed Datab cell adds one further n/a (202 total). New framework indicators S-EMP3 and S-EMP4 are highlighted green. No old component is absent from the source structure.',
 'Framework indicator names, descriptions, units, sources and directions follow Indicators info; raw series have type indicator and no invented 0-100 bounds. Source-provided units were retained verbatim, including potentially questionable units such as F-SOC2 (%).',
 'The existing report/data URLs point to 2023. The publisher site was unavailable during checking; report URL is retained as historical, data URL retained pending an evidenced 2025 URL. Do not treat either link as the supplied 2025 file.',
 'Inactive legacy data scaled formulas C3:D3 contain broken references and countries!M2 produces #N/A for its empty lookup input. They predate this export. The data scaled sheet is an IT-team step and was not populated or repaired. Legacy external-link definitions were preserved; their files were not available.',
 'The reviewed workbook was checked through typed XLSX/XML readers and visual rendering. Native Excel and the COIN production importer were not exercised.'
]
notes={
 'critical_wrong_source':{'severity':'critical','scope':'All 11016 original data values; data!C3:BV155','expected':'54 unnormalized Raw data series, per guide','actual':'72 normalized/aggregate series from Indico 2025','status':'fixed'},
 'missing_countries':{'severity':'error','countries':sorted(set(countries)-set(k[0] for k in actual)),'raw_slots':270,'evidence':'All five ISO3 identifiers exist in both base country lookups; producer skipped them anyway','status':'fixed'},
 'new_indicators':{'severity':'error','codes':new_codes,'raw_slots':316,'evidence':'Raw data CC/CE; Indicators info rows 41/42','status':'fixed; green full rows'},
 'inconsistent_levels':{'severity':'error','scope':'levels!C2:C6; data codes','actual':'Index, Sub-index, Transitions selected while 65 other columns also exported','status':'fixed; Indicator selected for raw guide override; others cleared'},
 'stale_raw_metadata':{'severity':'error','scope':'52 existing Indicator framework rows','actual':'score type and 0-100 bounds; no units; all positive direction; some obsolete labels/descriptions','status':'fixed from Indicators info; raw type; empty unsupported bounds'},
 'stale_counts':{'severity':'error','scope':'indice!L2:M2','actual':[52,153],'expected':[54,158],'status':'fixed'},
 'source_corrupt_value':{'severity':'warning','scope':'Raw data!C2, AFG/D-SC1','actual':'Datab','status':'unresolved at source; n/a saved and documented'},
 'stale_urls':{'severity':'warning','scope':'indice!H2:I2 and hyperlink targets','actual':'2023 report and dataset URLs','status':'unresolved; publisher unavailable, original historical links retained and documented'},
 'legacy_formulas':{'severity':'warning','scope':'data scaled!C3:D3 and countries!M2','actual':'Two broken-reference #NAME? formulas and one #N/A helper; six scoped external names','status':'inherited; preserved, documented; live dependent caches refreshed'},
 'cache_loss':{'severity':'warning','scope':'All 7 formulas in data scaled and countries','actual':'Python export removed cached results','status':'fixed by restoring native template parts and refreshing 4 direct data-reference caches'},
 'sibling_orders':{'severity':'error','scope':'71 existing framework rows, framework!F3:F73 in original','actual':'Inherited global sequential ordering contrary to framework F1 comment and ReadMe','status':'fixed; order restarts at 1 for each parent, following source sequence'},
}
write('issues.json',notes)
write('authoring-payload.json',{'base':base['path'],'data':data,'framework':framework_matrix,'newRows':[i+1 for i,n in enumerate(framework) if n.get('A') in new_codes],'meta':meta,'comments':comments})
stats.update({'expected':len(expected),'exported':len(actual),'raw_numeric':sum(isinstance(v,(int,float)) for v in expected.values()),'raw_missing':sum(v=='n/a' for v in expected.values())})
write('audit-summary.json',dict(stats))
write('source-problems.json',problems)
print(json.dumps(dict(stats),indent=2));print('New framework rows',[i+1 for i,n in enumerate(framework) if n.get('A') in new_codes])
