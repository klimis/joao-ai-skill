import json,hashlib,copy,re,collections,unicodedata
from pathlib import Path
import openpyxl
RUN=Path(__file__).resolve().parent;INDEX=RUN.parents[3];OUT=RUN.parents[1]
SOURCE=next((INDEX/'input/source').glob('*.xlsx'));BASE=next((INDEX/'input/base').glob('*.xlsx'));EXPORT=OUT/'export.xlsx'
sw=openpyxl.load_workbook(SOURCE,data_only=True);bw=openpyxl.load_workbook(BASE,data_only=False);ew=openpyxl.load_workbook(EXPORT,data_only=False)
def key(v):return str(v).strip().rstrip('.')
def label(v):return ' '.join(unicodedata.normalize('NFKC',str(v)).casefold().split())
base=[list(r[:21]) for r in bw['framework'].iter_rows(min_row=2,values_only=True) if r[0] is not None]
base_by_code={key(f[0]):f for f in base};byname={label(f[1]):f for f in base if f[3]=='Indicator'}
aliases={'domestic market scale':'4.1.4','government promotion of emerging technologies':'2.3.3'}
new_ids={'2.1.1':'2.1.7','2.2.2':'2.2.6','2.2.4':'2.2.7','2.3.2':'2.3.5','2.3.4':'2.3.6','4.1.1':'4.1.7','4.1.3':'4.1.8'}
s=sw['NRI 2025'];aggregate_columns=[3,*range(5,9),*range(13,25)]
mapping=[];framework=[];used=set();new=[];renames=[]
for ci in aggregate_columns:
 src=key(s.cell(2,ci).value);src='NRI' if src=='NRI.score' else src
 f=copy.deepcopy(base_by_code[src]);framework.append(f);used.add(src)
 mapping.append({'source_column':openpyxl.utils.get_column_letter(ci),'source_code':src,'saved_code':f[0],'name':s.cell(1,ci).value,'role':f[3],'basis':'exact aggregate code/name match'})
for ci in range(37,90):
 src=key(s.cell(2,ci).value);name=s.cell(1,ci).value;parent=src.rsplit('.',1)[0];order=int(src.split('.')[-1])
 if label(name) in byname:f=copy.deepcopy(byname[label(name)]);basis='exact indicator name; preserve stable base identity'
 elif label(name) in aliases:
  f=copy.deepcopy(base_by_code[aliases[label(name)]]);basis='supported wording change in same methodological role'
  renames.append({'code':f[0],'base_name':f[1],'source_name':name});f[1]=name;f[2]=name
 else:
  assert src in new_ids,(src,name)
  f=[None]*21;f[:6]=[new_ids[src],name,name,'Indicator',parent,order];f[10]=1;basis='new metric; do not reuse an old code for a different measure';new.append({'code':f[0],'name':name,'source_code':src})
 assert key(f[0]) not in used
 used.add(key(f[0]));f[4]=parent;f[5]=order;f[13]='score';f[15]=0;f[16]=100;f[12]=None
 f[20]='Normalised scores used by user request. See Comments.'
 framework.append(f)
 mapping.append({'source_column':openpyxl.utils.get_column_letter(ci),'source_code':src,'saved_code':f[0],'name':name,'role':'Indicator','basis':basis})
removed=[{'code':f[0],'name':f[1],'reason':'Not present in the 2025 source framework by indicator identity; do not conflate reused source numbers with former metrics.'} for f in base if key(f[0]) not in used]
assert len(framework)==70 and len(new)==7 and len(removed)==12
rows=[];expected={};evidence={};missingmarkers=collections.Counter();countries=[]
for ri in range(3,s.max_row+1):
 country=s.cell(ri,1).value
 if country is None:continue
 country=key(country).upper();country='XKX' if country in ['XXK','XKK','XKX'] else country
 year=s.cell(ri,2).value;assert year==2025
 countries.append(country);values=[]
 for m in mapping:
  coord=f'{m["source_column"]}{ri}';value=s[coord].value
  if value is None or isinstance(value,str) and value.strip().casefold() in ['n/a','na','..','-','']:
   missingmarkers[str(value)]+=1;value='n/a'
  else:assert isinstance(value,(int,float)) and not isinstance(value,bool)
  k=(country,year,key(m['saved_code']));assert k not in expected
  expected[k]=value;evidence[k]=f'NRI 2025!{coord}';values.append(value)
 rows.append([country,year,*values])
assert len(countries)==len(set(countries))==127
actual={};duplicates=[]
headers=[ew['data'].cell(2,c).value for c in range(3,ew['data'].max_column+1)]
for ri,row in enumerate(ew['data'].iter_rows(min_row=3,values_only=True),3):
 if row[0] is None:continue
 for ci,code in enumerate(headers,2):
  if code is None:continue
  k=(key(row[0]).upper(),row[1],key(code));
  if k in actual:duplicates.append(k)
  actual[k]=row[ci]
missing=[{'key':k,'value':v,'source':evidence[k]} for k,v in expected.items() if k not in actual]
mismatch=[{'key':k,'original':actual[k],'expected':v,'source':evidence[k]} for k,v in expected.items() if k in actual and actual[k]!=v]
extra=[{'key':k,'value':v} for k,v in actual.items() if k not in expected]
aggregate_codes={key(m['saved_code']) for m in mapping if m['role']!='Indicator'}
summary={'version':1,'original_rows':len(actual)//17,'source_countries':len(rows),'expected_slots':len(expected),'source_numeric':sum(isinstance(v,(int,float)) for v in expected.values()),'source_n_a':sum(v=='n/a' for v in expected.values()),'original_values':len(actual),'matched':len(actual)-len(mismatch)-len(extra),'mismatch':len(mismatch),'missing':len(missing),'missing_numeric':sum(isinstance(x['value'],(int,float)) for x in missing),'extra':len(extra),'duplicates':duplicates,'missing_countries':sorted(set(countries)-{k[0] for k in actual}),'missing_aggregate_values':sum(x['key'][2] in aggregate_codes for x in missing),'missing_indicator_numeric':sum(x['key'][2] not in aggregate_codes and isinstance(x['value'],(int,float)) for x in missing),'removed':removed,'new':new,'renames':renames,'hashes':{str(p):hashlib.sha256(p.read_bytes()).hexdigest() for p in [SOURCE,BASE,EXPORT,INDEX/'input/user/guide.txt']}}
edits={'indice':{'D2':2025,'L2':53,'M2':127,'H2':'https://download.networkreadinessindex.org/reports/data/2025/nri-2025.pdf','I2':'https://download.networkreadinessindex.org/reports/data/2025/nri-2025-dataset.xlsx','J2':'https://publications.jrc.ec.europa.eu/repository/handle/JRC145916'},'levels':{'C5':'x'},'data scaled':{'C3':None,'D3':None},'countries':{'M2':{'formula':'=IF(L2="","",VLOOKUP(L2,$G$2:$H$246,2,0))'}}}
notes=[
 'NRI 2025: 127 economies, one overall index, four pillars, twelve sub-pillars and 53 base indicators. Restored Trinidad and Tobago (TTO), which was omitted by the original export. Release year remains 2025.',
 'Normalised indicator scores used by explicit user request. Raw values are absent from the supplied source; public raw-value availability has not been established. All 53 indicators are flagged. Scores were not rescaled. Scale is recorded in framework type=score, min=0, max=100. No raw units are claimed.',
 'Fallback indicator codes: '+', '.join(key(f[0]) for f in framework if f[3]=='Indicator')+'.',
 'Removed 12 old indicator definitions absent by identity from the 2025 source. Reused publication numbers do not establish metric continuity. New measures have unique stable codes and green rows. Continuing measures keep their base codes, so some saved codes differ from the 2025 publication numbers.',
 *['Removed '+key(f['code'])+' — '+f['name']+'. Not present in the 2025 source framework by identity.' for f in removed],
 'Added 7 current measures: '+', '.join(key(f['code'])+' '+f['name'] for f in new)+'.',
 'Changed code correspondence (2025 publication to saved stable code): '+', '.join(m['source_code']+' → '+key(m['saved_code']) for m in mapping if m['source_code']!=key(m['saved_code']))+'.',
 'Wording changes supported by current source labels: '+', '.join(key(r['code'])+' '+r['base_name']+' → '+r['source_name'] for r in renames)+'.',
 'Data source: NRI 2025 sheet only, as specified by the local guide. Score blocks C, E:H, M:X and AK:CK were used. Duplicate rank blocks I:L, Y:AJ and CL:EL and other presentation sheets were excluded. Source n/a values are preserved.',
 'Indicator count, entity count, report/data links and JRC audit link were updated. The original indice description is preserved unchanged. Broken legacy scaling examples were cleared and the blank country lookup was guarded.',
 'The source’s auxiliary T1 NRI R&S sheet contains 508 broken-reference formulas. It is not authoritative, was excluded per guide and was not changed. The 2024 labels on two auxiliary report tables are also outside the selected 2025 data sheet.'
]
plan={'base':str(BASE),'original':str(EXPORT),'framework':framework,'mapping':mapping,'rows':sorted(rows),'edits':edits,'notes':notes,'new_codes':[f['code'] for f in new],'removed':removed,'links':{'H2':edits['indice']['H2'],'I2':edits['indice']['I2'],'J2':edits['indice']['J2']},'protected_description':ew['indice']['K2'].value}
for name,obj in [('audit.json',summary),('mapping.json',{'series':mapping,'removed':removed,'new':new,'renames':renames}),('edit-plan.json',plan),('value-comparison.json',{'missing':missing,'mismatch':mismatch,'extra':extra,'all':[{'key':k,'expected':v,'original':actual.get(k),'source':evidence[k]} for k,v in expected.items()]})]:
 (RUN/name).write_text(json.dumps(obj,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({k:v for k,v in summary.items() if k not in ['hashes','removed','new']},ensure_ascii=False,indent=2))
