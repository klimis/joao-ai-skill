import json,collections,hashlib,unicodedata
from pathlib import Path
import openpyxl
RUN=Path(__file__).resolve().parent
INDEX=RUN.parents[3]; OUT=RUN.parents[1]
SOURCE=next((INDEX/'input/source').glob('*.xlsx'));BASE=next((INDEX/'input/base').glob('*.xlsx'));EXPORT=OUT/'export.xlsx'
def norm(s):return ' '.join(unicodedata.normalize('NFKC',str(s)).replace('’',"'").casefold().split())
sw=openpyxl.load_workbook(SOURCE,data_only=True);bw=openpyxl.load_workbook(BASE,data_only=False);ew=openpyxl.load_workbook(EXPORT,data_only=False)
lookup={norm(r[6]):r[7] for r in bw['countries'].iter_rows(min_row=2,values_only=True) if r[6]}
aliases={'Gambia':'GMB','South Korea':'KOR','North Macedonia':'MKD','DR Congo':'COD','Côte d’Ivoire':'CIV','Türkiye':'TUR','Viet Nam':'VNM','Iran, Islamic Rep.':'IRN','Laos':'LAO','Tanzania':'TZA','Moldova':'MDA','Russian Federation':'RUS','Bolivia':'BOL','Venezuela':'VEN'}
lookup.update({norm(k):v for k,v in aliases.items()})
codes=['CGGI','LFS','RLP','SIN','FST','AMP','GIR','HPR']
expected={};evidence={};rows=[];unmapped=[]
for ri,r in enumerate(sw.active.iter_rows(min_row=2,values_only=True),2):
 year,name,*vals=r
 code=lookup.get(norm(name))
 if not code:unmapped.append(name);continue
 row=[code,year]+[float(v) if v is not None else 'n/a' for v in vals];rows.append(row)
 for ci,(c,v) in enumerate(zip(codes,row[2:]),3):
  k=(code,year,c);assert k not in expected
  expected[k]=v;evidence[k]=f'DataTable!{openpyxl.utils.get_column_letter(ci)}{ri}'
assert not unmapped,unmapped
headers=[ew['data'].cell(2,c).value for c in range(3,11)]
actual={};duplicates=[]
for r in ew['data'].iter_rows(min_row=3,values_only=True):
 if r[0] is None:continue
 for c,v in zip(headers,r[2:10]):
  k=(r[0],r[1],c)
  if k in actual:duplicates.append(k)
  actual[k]=v
missing=[{'key':k,'value':v,'source':evidence[k]} for k,v in expected.items() if k not in actual]
mismatch=[{'key':k,'actual':actual[k],'expected':v,'source':evidence[k]} for k,v in expected.items() if k in actual and (type(actual[k]) not in (int,float) or actual[k]!=v)]
extra=[{'key':k,'value':v} for k,v in actual.items() if k not in expected]
baseobs={}
for r in bw['data'].iter_rows(min_row=3,values_only=True):
 if r[0]:
  for c,v in zip(codes,r[2:10]):baseobs[(r[0],r[1],c)]=v
basechanges=[{'key':k,'base':baseobs[k],'source':v} for k,v in expected.items() if k in baseobs and v!=baseobs[k]]
framework=[[bw['framework'].cell(r,c).value for c in range(1,25)] for r in range(2,45)]
summary={'version':2,'source_rows':len(rows),'source_years':sorted(set(r[1] for r in rows)),'original_rows':len(actual)//8,'expected_values':len(expected),'original_values':len(actual),'matched':len(actual)-len(mismatch)-len(extra),'missing':len(missing),'mismatched':len(mismatch),'extra':len(extra),'duplicates':duplicates,'missing_countries':sorted(set(m['key'][0] for m in missing)),'base_source_changed_values':len(basechanges),'hashes':{str(p):hashlib.sha256(p.read_bytes()).hexdigest() for p in [SOURCE,BASE,EXPORT,INDEX/'input/user/guide.txt']}}
mapping={'headers':dict(zip([sw.active.cell(1,c).value for c in range(3,11)],codes)),'country_aliases':aliases,'rows':sorted(rows),'framework':framework,'source':str(SOURCE),'base':str(BASE),'original':str(EXPORT)}
for name,obj in [('audit.json',summary),('mapping.json',mapping),('value-comparison.json',{'missing':missing,'mismatch':mismatch,'extra':extra,'all': [{'key':k,'source':evidence[k],'expected':v,'actual':actual.get(k)} for k,v in expected.items()]}),('base-source-differences.json',basechanges)]:
 (RUN/name).write_text(json.dumps(obj,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(summary,indent=2))
