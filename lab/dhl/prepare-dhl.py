"""Read this source pair and normalize each sheet's score block."""
import json
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter

d=Path(__file__).resolve().parent
base='data-hub_index_DHL Global Connectedness Index_2023.xlsx'
source='global-connectedness-scores-ranks-2001-2024.xlsx'
mapping={'Global Connectedness':'DHL','Depth':'C1','Breadth':'C2','Trade':'D1','Capital':'D2','Information':'D3','People':'D4'}
aliases={'Bolivia, Plurinational State of':'BOL','Cabo Verde':'CPV','Czechia':'CZE',"Côte d'Ivoire":'CIV','Eswatini':'SWZ','Gambia':'GMB','Hong Kong SAR, China':'HKG','Iran, Islamic Republic of':'IRN','Korea, Republic of':'KOR',"Lao People's Democratic Republic":'LAO','Macau SAR, China':'MAC','North Macedonia':'MKD','Russian Federation':'RUS','St. Kitts and Nevis':'KNA','St. Lucia':'LCA','St. Vincent and the Grenadines':'VCT','Syrian Arab Republic':'SYR','Taiwan, China':'TWN','Tanzania, United Republic of':'TZA','Türkiye':'TUR','Venezuela, Bolivarian Republic of':'VEN','Viet Nam':'VNM'}
b=openpyxl.load_workbook(d/base,data_only=True)
s=openpyxl.load_workbook(d/source,data_only=True)
try:
 lookup={r[6]:r[3] for r in list(b['countries'].values)[1:] if r[6] and r[3]}
 assert set(aliases.values())<=set(lookup.values())
 lookup.update(aliases)
 assert set(s.sheetnames)==set(mapping)
 records={}; audit=[]; profiles=[]
 for name,code in mapping.items():
  sh=s[name]; rows=list(sh.values); headers=list(rows[0][1:]); half=len(headers)//2
  assert headers[:half]==headers[half:]
  assert headers[:half]==list(range(2017 if name=='Information' else 2001,2025))
  assert not sh.merged_cells
  seen=set(); numeric=0
  for r,row in enumerate(rows[1:],2):
   country=lookup[row[0]]; assert country not in seen;seen.add(country)
   for c,year in enumerate(headers[:half],2):
    value=row[c-1];assert value is None or isinstance(value,(int,float))
    rank=row[c+half-1];assert rank is None or isinstance(rank,int) and 1<=rank<=len(rows)-1
    assert (value is None)==(rank is None)
    numeric+=value is not None
    records.setdefault((country,year),{})[code]='n/a' if value is None else value
    audit.append({'sheet':name,'cell':f'{get_column_letter(c)}{r}','country':country,'sourceCountry':row[0],'year':year,'code':code,'value':'n/a' if value is None else value})
  # The second block consists of ranks in descending score order, not additional years.
  for i in range(half):
   ranked=sorted((row[1+i],row[1+i+half]) for row in rows[1:] if row[1+i] is not None)
   assert all(a[1]>=z[1] for a,z in zip(ranked,ranked[1:]))
  profiles.append({'sheet':name,'code':code,'countries':len(seen),'years':headers[:half],'scoreColumns':f'B:{get_column_letter(half+1)}','excludedRankColumns':f'{get_column_letter(half+2)}:{get_column_letter(2*half+1)}','numericScores':numeric})
 fw=[list(r[:21]) for r in b['framework'].values if r[0]]
 codes=list(mapping.values()); missing=[r[0] for r in fw[1:] if r[0] not in codes]
 matrix=[['Source years 2001–2024. Scores only.'],['unit code','year',*codes]]
 matrix += [[country,year,*[v.get(c,'n/a') for c in codes]] for (country,year),v in sorted(records.items())]
 plan={'base':base,'source':source,'guide':'guide.txt','guideRules':(d/'guide.txt').read_text(),'mapping':mapping,'aliases':aliases,'profiles':profiles,'codes':codes,'missingComponents':missing,'newComponents':[],'framework':fw,'data':matrix,'countries':len({k[0] for k in records}),'rows':len(records),'numericScores':sum(isinstance(v,(int,float)) for row in matrix[2:] for v in row[2:]),'notes':["Guide's Breath refers to source Breadth and existing C2 (named Breath in base). Uppercase template codes retained.",'Guide and data-sheet instructions preserve source years, overriding the generic release-year instruction in ReadMe.','D1-D4 mapping follows the explicit guide; existing hierarchy retained. D5-D8 and I1-I35 are absent from source and retained red.','Only seven source score components are placed in data, as in the base. No raw indicator scores or rank columns imported.','Source supplies no publication/edition year; unrelated indice metadata remains as supplied in the base.','Information covers 2017–2024 only. Missing country/component/year values are n/a; no stale base scores retained.']}
 (d/'conversion-plan.json').write_text(json.dumps(plan,indent=2),encoding='utf-8')
 (d/'source-audit.json').write_text(json.dumps(audit,indent=2),encoding='utf-8')
 print(json.dumps({k:plan[k] for k in ['countries','rows','numericScores','missingComponents','profiles']},indent=2))
finally:b.close();s.close()
