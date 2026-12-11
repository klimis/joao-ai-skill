from pathlib import Path
import json,collections,unicodedata,copy,zipfile,posixpath
from lxml import etree as E
import openpyxl
RUN=Path(__file__).resolve().parent
p=json.loads((RUN/'inspection-independent.json').read_text(encoding='utf-8'))
norm=lambda v:' '.join(unicodedata.normalize('NFKC',str(v)).casefold().split())
base=p['base']['sheets'];export=p['export']['sheets'];source=p['source']['sheets']['in']['rows']
aliases={'Burma':'MMR','Cabo Verde':'CPV',"CÃ´te d'Ivoire":'CIV','Democratic Republic of Congo':'COD','Eswatini':'SWZ','Kosovo':'XKX','Kyrgyz Republic':'KGZ','North Macedonia':'MKD','Republic of Congo':'COG','SÃ£o TomÃ© and PrÃ\xadncipe':'STP','The Bahamas':'BHS','The Philippines':'PHL','TÃ¼rkiye':'TUR'}
lookup={norm(r[6]):r[3] for r in base['countries']['rows'][1:] if r[6]};lookup.update({norm(k):v for k,v in aliases.items()})
fw=[copy.deepcopy(r) for r in base['framework']['rows'][1:] if r[0]]
mapping={norm(r[1]):r[0] for r in fw if r[3]=='Component'};mapping[norm('Overall Score')]='IEF'
source_codes=[mapping[norm(name)] for name in source[0][2:]]
expected={};evidence=[];countries={};records={}
for ri,row in enumerate(source[1:],2):
 country=lookup[norm(row[0])];assert country not in countries;countries[country]=row[0];assert row[1]==2026
 values={}
 for ci,(code,v) in enumerate(zip(source_codes,row[2:]),3):
  v='n/a' if v is None or isinstance(v,str) and norm(v)=='n/a' else v
  assert v=='n/a' or isinstance(v,(int,float)) and not isinstance(v,bool) and 0<=v<=100
  key=(country,2026,code);assert key not in expected;expected[key]=v;values[code]=v
  evidence.append({'country':country,'source_country':row[0],'year':2026,'code':code,'value':v,'source_cell':'in!'+openpyxl.utils.get_column_letter(ci)+str(ri)})
 records[country]=values
original={};duplicates=[]
headers=export['data']['rows'][1]
for ri,row in enumerate(export['data']['rows'][2:],3):
 if not row[0]:continue
 for ci,code in enumerate(headers[2:],2):
  if not code:continue
  key=(str(row[0]).upper(),row[1],code)
  if key in original:duplicates.append(key)
  original[key]=row[ci]
missing=sorted(set(expected)-set(original));extra=sorted(set(original)-set(expected));mismatch=[{'key':k,'actual':original[k],'expected':expected[k]} for k in set(expected)&set(original) if expected[k]!=original[k]]
comparison={'source_countries':len(countries),'original_countries':len({k[0] for k in original}),'expected_slots':len(expected),'source_numeric':sum(isinstance(v,(int,float)) for v in expected.values()),'source_missing_markers':sum(v=='n/a' for v in expected.values()),'original_slots':len(original),'matched':sum(expected[k]==original[k] for k in set(expected)&set(original)),'mismatched':len(mismatch),'missing_slots':len(missing),'missing_numeric':sum(isinstance(expected[k],(int,float)) for k in missing),'missing_marker_slots':sum(expected[k]=='n/a' for k in missing),'extra':len(extra),'duplicates':len(duplicates),'omitted_countries':[{'code':k,'source_name':countries[k]} for k in sorted(set(countries)-{k[0] for k in original})]}
assert len(countries)==184 and len(source_codes)==13
assert not mismatch and not extra and not duplicates
publisher='https://economicfreedom.heritage.org/pages/about';method='https://static.heritage.org/index/pdf/2026/2026_indexofeconomicfreedom_methodology.pdf'
# All existing sub-factors remain in the current methodology. Add two evidenced inputs absent from the base.
for code,name,parent,description,unit in [
 ('GOV_GS_1','Average government expenditure as a percentage of GDP','GOV_GS','Average total government spending at all levels as a percentage of GDP for the most recent three years.','% of GDP'),
 ('OPE_IF_8','Additional investment-policy penalty','OPE_IF','Additional deduction for security problems, missing basic investment infrastructure or other policies creating uncertainty.','penalty points')]:
 row=[None]*24;row[:6]=[code,name,description,'Sub-factor',parent,1 if code=='GOV_GS_1' else 8];row[9]='The Heritage Foundation, 2026 methodology';row[10]=method;row[13]=unit;row[16]='indicator';fw.append(row)
orders=collections.Counter();aggregate=[]
raw_units={'GOV_TB_1':'%','GOV_TB_2':'%','GOV_TB_3':'% of GDP','GOV_FH_1':'% of GDP','GOV_FH_2':'% of GDP','REG_MF_1':'% annual inflation','REG_MF_2':'penalty points','OPE_TF_1':'% tariff rate','OPE_TF_2':'penalty points','REG_LF_8':'Yes/No','REG_LF_9':'Yes/No','REG_BF_4':'Women, Business and the Law points (0-100)'}
unresolved_units=[]
for row in fw:
 orders[row[4]]+=1;row[5]=orders[row[4]]
 if row[3]!='Sub-factor':
  aggregate.append(row[0]);row[16]='score';row[18]=0;row[19]=100
  if row[0]=='IEF':row[15]=2026
  elif row[3]=='Component':row[15]='Generally Q3 2024 - Q2 2025'
  else:row[23]='No pillar score supplied. See Comments.'
 else:
  row[23]='Raw data unavailable. See Comments.'
  if row[0] in raw_units:row[13]=raw_units[row[0]];row[16]='categorical' if row[0] in ['REG_LF_8','REG_LF_9'] else 'indicator'
  if row[0] in ['REG_LF_8','REG_LF_9']:row[20]='Yes/No';row[21]='Yes/No'
  if not row[13]:unresolved_units.append(row[0]);row[23]='Raw data/unit unresolved. See Comments.'
rows=[[c,2026,*[records[c].get(code,'n/a') for code in aggregate]] for c in sorted(records)]
notes=[
 'Source coverage: 184 countries, 2026 edition, one source sheet. The filename suffix 2017 is not a data year. All 13 source score series are preserved without rescaling.',
 'Restored 11 omitted countries: '+', '.join(x['code'] for x in comparison['omitted_countries'])+'. Reviewed country-name aliases and encoding defects are documented in the audit. Kosovo is saved as XKX.',
 'Composite index: overall IEF and twelve economic-freedom components are published scores, with type=score, min=0, max=100. Component scores are aggregates of underlying sub-factors. They are not raw sub-factor values or normalised fallback observations.',
 'The four pillars RUL, GOV, REG and OPE are retained structural categories. Their score columns are n/a because pillar scores are not in the supplied source. No pillar averages or overall scores were calculated.',
 'The current framework retains all 60 original nodes and adds GOV_GS_1 (average government expenditure, % of GDP) and OPE_IF_8 (additional investment-policy penalty, penalty points). These two definitions are green. No components were removed: the existing nodes remain methodologically supported.',
 'Raw values for all 45 sub-factor definitions are absent from the supplied source. The Sub-factor data level remains unselected. Public raw-value availability and some raw units/assessment coding remain unresolved. No raw observations or normalised fallbacks were invented.',
 'Metadata corrected: number indicators is the publisher-defined twelve economic freedoms, not 43 sub-factor rows. Number entities is 184. Updated the overall reference year and the general component measurement window to the 2026 methodology.',
 'Sibling order now restarts within each parent. Framework/level named ranges and the country lookup were reconciled. The current Comments entries replace the prior empty review body.',
 'The original indice.description is unchanged. Its claim that every component is min-max normalised is too broad: the publisher uses several scoring rules. This issue is documented here without changing that field.',
 'Two broken scaling examples inherited from the base were cleared. The country-lookup example now stays blank for blank input and returns n/a for an unmatched name. Native template annotations, drawings and custom XML were restored where the export had lost them.',
 'Verified against Heritage 2026 methodology: '+method+' . General study window: second half of 2024 through first half of 2025, with component-specific historical inputs.'
]
plan={'base':p['base']['path'],'original':p['export']['path'],'source':p['source']['path'],'output':str(Path(p['export']['path']).with_name('export_newversion.xlsx')),'framework':fw,'aggregate_codes':aggregate,'source_codes':source_codes,'rows':rows,'aliases':aliases,'new_codes':['GOV_GS_1','OPE_IF_8'],'removed':[],'notes':notes,'comparison':comparison,'unresolved_unit_codes':unresolved_units,'protected_description':export['indice']['rows'][1][10],'edits':{'indice':{'L2':12,'M2':184,'G2':'https://economicfreedom.heritage.org/','H2':method,'I2':'https://economicfreedom.heritage.org/pages/all-country-scores'},'levels':{'C3':'x'}},'country_row':[246,'XK','XK','XKX','XK','Kosovo','Kosovo','XKX',4]}
(RUN/'plan.json').write_text(json.dumps(plan,ensure_ascii=False,indent=2),encoding='utf-8');(RUN/'source-evidence.json').write_text(json.dumps(evidence,ensure_ascii=False,indent=2),encoding='utf-8');(RUN/'original-comparison.json').write_text(json.dumps({'summary':comparison,'missing_keys':missing,'extra_keys':extra,'mismatches':mismatch,'duplicates':duplicates},ensure_ascii=False,indent=2),encoding='utf-8')
# Compact staging copy: remove only unused formatted rows outside the authored data/framework/country regions.
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda t:'{'+N+'}'+t
with zipfile.ZipFile(plan['original']) as z:
 parts={n:z.read(n) for n in z.namelist()};book=E.fromstring(parts['xl/workbook.xml']);rels={r.get('Id'):r.get('Target') for r in E.fromstring(parts['xl/_rels/workbook.xml.rels'])}
 for sheet in book.find(q('sheets')):
  name=sheet.get('name')
  if name not in ['data','framework','countries']:continue
  target=rels[sheet.get('{'+R+'}id')];sp=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target);tree=E.fromstring(parts[sp]);sd=tree.find(q('sheetData'));limit={'data':186,'framework':63,'countries':247}[name]
  for row in list(sd):
   if int(row.get('r'))>limit:
    assert not any(c.find(q('v')) is not None or c.find(q('is')) is not None or c.find(q('f')) is not None for c in row);sd.remove(row)
  dim=tree.find(q('dimension'));dim.set('ref','A1:'+{'data':'Y186','framework':'X63','countries':'M247'}[name]);parts[sp]=E.tostring(tree,xml_declaration=True,encoding='UTF-8',standalone=True)
 with zipfile.ZipFile(RUN/'staging.xlsx','w',zipfile.ZIP_DEFLATED) as out:
  for name,data in parts.items():out.writestr(name,data)
print(json.dumps(comparison,ensure_ascii=False,indent=2));print('framework nodes',len(fw),'aggregates',len(aggregate),'raw sub-factors',sum(r[3]=='Sub-factor' for r in fw),'units unresolved',len(unresolved_units))
