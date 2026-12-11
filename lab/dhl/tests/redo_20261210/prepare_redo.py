import json,copy,hashlib,unicodedata,collections
from pathlib import Path
import openpyxl
RUN=Path(__file__).resolve().parent;D=RUN.parents[1]
BASE=D/'data-hub_index_DHL Global Connectedness Index_2023.xlsx';SOURCE=D/'global-connectedness-scores-ranks-2001-2024.xlsx';OLD=D/'data-hub_index_DHL Global Connectedness Index_2023_newversion.xlsx'
b=openpyxl.load_workbook(BASE,data_only=False);s=openpyxl.load_workbook(SOURCE,data_only=False);old=openpyxl.load_workbook(OLD,data_only=False)
def norm(v):return ' '.join(unicodedata.normalize('NFKC',str(v)).casefold().split())
aliases={'Bolivia, Plurinational State of':'BOL','Cabo Verde':'CPV','Czechia':'CZE',"Côte d'Ivoire":'CIV','Eswatini':'SWZ','Gambia':'GMB','Hong Kong SAR, China':'HKG','Iran, Islamic Republic of':'IRN','Korea, Republic of':'KOR',"Lao People's Democratic Republic":'LAO','Macau SAR, China':'MAC','North Macedonia':'MKD','Russian Federation':'RUS','St. Kitts and Nevis':'KNA','St. Lucia':'LCA','St. Vincent and the Grenadines':'VCT','Syrian Arab Republic':'SYR','Taiwan, China':'TWN','Tanzania, United Republic of':'TZA','Türkiye':'TUR','Venezuela, Bolivarian Republic of':'VEN','Viet Nam':'VNM'}
lookup={norm(r[6]):r[3] for r in b['countries'].iter_rows(min_row=2,values_only=True) if r[6]};lookup.update({norm(k):v for k,v in aliases.items()})
source_map={'Global Connectedness':'DHL','Depth':'C1','Breadth':'C2','Trade':'P1','Capital':'P2','Information':'P3','People':'P4'}
records={};audit=[];profiles=[]
for name,code in source_map.items():
 sh=s[name];headers=[c.value for c in sh[1]];half=(len(headers)-1)//2;years=headers[1:half+1];assert years==headers[half+1:]
 seen=set();count=0
 for ri,row in enumerate(sh.iter_rows(min_row=2,values_only=True),2):
  country=lookup[norm(row[0])];country='XKX' if country.upper() in ['XXK','XKK','XKX'] else country
  assert country not in seen;seen.add(country)
  for ci,y in enumerate(years,2):
   value=row[ci-1];rank=row[ci+half-1];assert value is None or isinstance(value,(int,float));assert (value is None)==(rank is None)
   if rank is not None:assert isinstance(rank,int) and 1<=rank<=len(seen)+sh.max_row
   k=(country,y);assert code not in records.setdefault(k,{})
   value='n/a' if value is None else value;records[k][code]=value;count+=value!='n/a'
   audit.append({'sheet':name,'cell':f'{openpyxl.utils.get_column_letter(ci)}{ri}','country':country,'source_country':row[0],'year':y,'code':code,'value':value})
 for ci in range(half):
  ranked=sorted((r[ci+1],r[ci+half+1]) for r in sh.iter_rows(min_row=2,values_only=True) if r[ci+1] is not None)
  assert all(x[1]>=z[1] for x,z in zip(ranked,ranked[1:]))
 profiles.append({'sheet':name,'code':code,'countries':len(seen),'years':years,'numeric':count,'score_columns':f'B:{openpyxl.utils.get_column_letter(half+1)}','excluded_ranks':f'{openpyxl.utils.get_column_letter(half+2)}:{openpyxl.utils.get_column_letter(2*half+1)}'})
basefw={r[0]:list(r[:21]) for r in b['framework'].iter_rows(min_row=2,values_only=True) if r[0]};fw=[];new=[]
for code in ['DHL','C1','C2',*[f'D{i}' for i in range(1,9)]]:
 f=copy.deepcopy(basefw[code]);f[13]='score';f[15]=0;f[16]=100;f[5]=1 if code=='DHL' else int(code[1:]) if code[0]=='C' else (int(code[1:])-1)%4+1
 if code=='C2':f[1]='Breadth'
 if code.startswith('D') and code!='DHL':f[20]='Split-pillar score unavailable in supplied workbook. See Comments.'
 fw.append(f)
for i,name in enumerate(['Trade','Capital','Information','People'],1):
 f=[None]*21;f[:6]=[f'P{i}',name+' (combined depth and breadth)',f'Published combined {name.lower()} pillar score.','Pillar','DHL',i+2];f[10]=1;f[13]='score';f[15]=0;f[16]=100;fw.append(f);new.append(f[0])
# Current country-level flow families and directional variables, Table 8.1 and country profiles.
groups={
 'D1':[('I1','Goods exports','% of GDP'),('I2','Goods imports','% of GDP'),('I3','Services exports','% of GDP'),('I36','Services imports','% of GDP')],
 'D2':[('I37','Announced greenfield FDI outward','% of GDP'),('I38','Announced greenfield FDI inward','% of GDP'),('I39','M&A transactions outward','% of GDP'),('I40','M&A transactions inward','% of GDP'),('I4','FDI stock outward','% of GDP'),('I5','FDI stock inward','% of GDP'),('I6','FDI outflows','% of gross fixed capital formation'),('I7','FDI inflows','% of gross fixed capital formation'),('I8','Portfolio equity asset stock','% of market capitalization'),('I9','Portfolio equity liability stock','% of market capitalization')],
 'D3':[('I41','Online news traffic outward','online news traffic per inhabitant'),('I42','Online news traffic inward','online news traffic per inhabitant'),('I12','Scientific research collaboration','articles per million population'),('I43','Charges for use of intellectual property, receipts','% of GDP'),('I44','Charges for use of intellectual property, payments','% of GDP')],
 'D4':[('I15','Tourist departures','departures per inhabitant'),('I16','Tourist arrivals','arrivals per inhabitant'),('I17','University students outgoing','% of tertiary education enrollment'),('I18','University students incoming','% of tertiary education enrollment'),('I19','Emigrants','% of population'),('I20','Immigrants','% of population')],
 'D5':[('I21','Goods exports, breadth',None),('I22','Goods imports, breadth',None)],
 'D6':[('I45','Announced greenfield FDI outward, breadth',None),('I46','Announced greenfield FDI inward, breadth',None),('I47','M&A transactions outward, breadth',None),('I48','M&A transactions inward, breadth',None),('I23','FDI stock outward, breadth',None),('I24','FDI stock inward, breadth',None),('I27','Portfolio equity asset stock, breadth',None)],
 'D7':[('I29','Scientific research collaboration, breadth',None),('I49','Online news traffic outward, breadth',None),('I50','Online news traffic inward, breadth',None)],
 'D8':[('I32','Tourist arrivals, breadth',None),('I33','University students incoming, breadth',None),('I34','Emigrants, breadth',None),('I35','Immigrants, breadth',None)]}
for parent,leaves in groups.items():
 for order,(code,name,unit) in enumerate(leaves,1):
  f=copy.deepcopy(basefw[code]) if code in basefw else [None]*21
  if code not in basefw:new.append(code)
  f[:6]=[code,name,name+(' measured as '+unit+'.' if unit else ': similarity of the partner distribution to the world distribution.'),'Indicator',parent,order]
  if code in ['I41','I42']:f[2]=name+' measured per inhabitant. The precise traffic-count unit is not established from the supplied workbook.'
  f[9]='DHL / NYU Stern, Global Connectedness Report 2026';f[10]=1;f[12]=unit;f[13]='indicator' if unit else 'score';f[14]=None;f[15]=None if unit else 0;f[16]=None if unit else 100
  f[20]='No indicator observations in supplied workbook. See Comments.';fw.append(f)
assert len(fw)==56 and len(new)==19
retained={f[0] for f in fw};removed=[{'code':k,'name':v[1],'reason':'Not included in current country-level flow structure (2026 report Table 8.1), not removed merely for missing observations.'} for k,v in basefw.items() if k not in retained];assert len(removed)==9
codes=[f[0] for f in fw if f[3]!='Indicator'];rows=[[c,y,*[values.get(code,'n/a') for code in codes]] for (c,y),values in sorted(records.items())]
assert len(rows)==4320 and len(codes)==15
notes=[
 'Scope: 180 countries and territories, observation years 2001–2024. The source belongs to the publisher’s 2026 report. Observation years are preserved; they are not replaced with the publication year.',
 'Current methodological components are retained even where observations are unavailable, as requested. Framework: 15 aggregate nodes and 41 directional indicator definitions across 13 country-level flow families. The 14th flow type, international patenting, is used for global trends only.',
 'Approved guide correction: Trade/Capital/Information/People sheets contain combined depth-and-breadth scores. They now map to P1/P2/P3/P4. D1–D4 keep their depth-only meanings; D5–D8 keep their breadth-only meanings. All eight split-pillar score columns remain n/a because these scores are absent from the supplied workbook.',
 'All seven supplied aggregate series use published scores with type=score, min=0, max=100. No source score was rescaled. The other eight aggregate series have the same methodological score scale but no imported values.',
 'Indicator observations are unavailable in the supplied workbook. All 41 current indicator definitions remain with their published units or breadth-score scales. No raw values, normalised fallbacks or indicator-level observations were invented. Indicator level remains unselected.',
 'Removed nine obsolete definitions, based on the current country-level framework rather than missing data: '+', '.join(x['code']+' '+x['name'].strip() for x in removed)+'.',
 'Added four combined pillars P1–P4 and fifteen current directional indicators I36–I50 in green. Continuing components retain stable codes; current indicator wording, units and sources were aligned with the 2026 methodology.',
 'Information scores cover 2017–2024 only. Other unavailable country/component/year values remain n/a. All source ranks were excluded after checking their ordering against the scores.',
 'Refreshed release, periodicity, report/data URLs, entity count, contact and citation metadata. The original indice description is preserved unchanged. No current component is retained in red solely because its data are unavailable. Two obsolete broken scaling examples were cleared.',
 'Depth raw units are ratios or rates stated in each indicator unit field. Breadth leaf measures are distribution scores with structured 0–100 scales. No breadth indicator values are imported; raw data availability remains unresolved.',
 'The external researcher CSV describes additional split scores, but was not used to fill the supplied workbook’s gaps. Its depth/breadth fields appear in a different presentation form. The source Excel remains authoritative for all imported numeric values.'
]
edits={'indice':{'D2':2026,'E2':'Biennial','G2':'https://www.dhl.com/global-en/microsites/core/global-connectedness/report.html','H2':'https://www.dhl.com/content/dam/dhl/global/delivered/documents/pdf/dhl-global-connectedness-report-2026-complete.pdf','I2':'https://www.dhl.com/content/dam/dhl/global/delivered/documents/docs/global-connectedness-scores-ranks-2001-2024.xlsx','L2':41,'M2':180,'O2':'saltman@stern.nyu.edu','S2':'Altman, Steven A. and Bastian, Caroline R. (2026). DHL Global Connectedness Report 2026. DHL Group. DOI: 10.58153/rm518-hve77.'}}
plan={'base':str(BASE),'source':str(SOURCE),'output':str(OLD),'framework':fw,'new_codes':new,'removed':removed,'codes':codes,'rows':rows,'notes':notes,'edits':edits,'source_map':source_map,'aliases':aliases,'profiles':profiles,'protected_description':b['indice']['K2'].value,'hashes':{str(x):hashlib.sha256(x.read_bytes()).hexdigest() for x in [BASE,SOURCE,D/'guide.txt']},'prior_review_hash':hashlib.sha256(OLD.read_bytes()).hexdigest()}
(RUN/'plan.json').write_text(json.dumps(plan,ensure_ascii=False,indent=2),encoding='utf-8');(RUN/'source-evidence.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({'countries':180,'rows':len(rows),'numeric_scores':sum(isinstance(x,(int,float)) for row in rows for x in row[2:]),'framework':len(fw),'new':len(new),'removed':removed},ensure_ascii=False,indent=2))
