"""Add Category/Dimension records by ISO/year/published code, retaining inputs.

Uses native workbook XML because this dataset previously exceeded the full-size
spreadsheet engine heap. All existing numeric XML literals are retained.
"""
import copy,csv,hashlib,json,math,posixpath,shutil,zipfile
from collections import Counter
from pathlib import Path
from lxml import etree as E
import openpyxl
p=Path(__file__).parent;t=p/'tests';t.mkdir(exist_ok=True)
rp=p/'conversion.report.json';report=json.loads(rp.read_text(encoding='utf-8'));out=p/report['output'];src=p/'GGIndex_data_input.csv'
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda s:'{'+S+'}'+s
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {s.get('name'):(lambda a:a.lstrip('/') if a.startswith('/') else posixpath.normpath('xl/'+a))(rel[s.get('{'+R+'}id')]) for s in E.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
def col(n):
 s=''
 while n:n,r=divmod(n-1,26);s=chr(65+r)+s
 return s
def value(c,shared):
 if c is None:return ''
 if c.get('t')=='s':return ''.join(shared[int(c.find(q('v')).text)].itertext())
 if c.get('t')=='inlineStr':return ''.join(c.find(q('is')).itertext())
 v=c.find(q('v'));return v.text if v is not None else ''
def settext(c,v):
 for ch in list(c):c.remove(ch)
 c.set('t','inlineStr');E.SubElement(E.SubElement(c,q('is')),q('t')).text=v
def xml(n):return E.tostring(n,encoding='UTF-8',xml_declaration=True,standalone=True)
records=list(csv.DictReader(src.open(encoding='utf-8-sig',newline='')))
assert set(records[0])=={'Variable','Description','ISO','Value','Aggregation','Year','Continental_Rank','Income_Rank'}
assert set(r['Aggregation'] for r in records)=={'Category','Dimension','Index'}
selected=[r for r in records if r['Aggregation'] in ['Category','Dimension']]
scores={};locations={};missing=0
for rn,r in enumerate(records,2):
 if r['Aggregation'] not in ['Category','Dimension']:continue
 key=(r['ISO'],int(r['Year']),r['Variable']);assert key not in scores,key
 v=r['Value'].strip()
 if v.lower() in ['','n/a','na','nan','null']:v='n/a';missing+=1
 else:assert math.isfinite(float(v))
 scores[key]=v;locations[key]=rn
snapshot=t/'before-aggregates.xlsx'
if snapshot.exists():
 assert hashlib.sha256(snapshot.read_bytes()).digest()==hashlib.sha256(out.read_bytes()).digest(),'Workbook changed after snapshot'
else:shutil.copy2(out,snapshot)
with zipfile.ZipFile(snapshot) as z:
 paths=parts(z);shared=E.fromstring(z.read('xl/sharedStrings.xml'))
 fw=E.fromstring(z.read(paths['framework']));fwr=fw.find(q('sheetData'))
 framework=[]
 for row in fwr:
  if int(row.get('r'))==1:continue
  cells={''.join(filter(str.isalpha,c.get('r'))):c for c in row}
  code=value(cells.get('A'),shared)
  if code:framework.append({'code':code,'level':value(cells.get('D'),shared),'name':value(cells.get('B'),shared)})
 bycode={r['code']:r for r in framework}
 aggregates=[r['code'] for r in framework if r['level'] in ['Dimension','Pillar']]
 assert set(aggregates)=={k[2] for k in scores} and len(aggregates)==20
 for r in selected:assert bycode[r['Variable']]['level']==('Pillar' if r['Aggregation']=='Category' else 'Dimension')
 data=E.fromstring(z.read(paths['data']));sd=data.find(q('sheetData'));rows=list(sd)
 oldheaders=[value(c,shared) for c in rows[1]];assert oldheaders[:3]==['unit code','year','GGI']
 oldcols={col(i+1):code for i,code in enumerate(oldheaders)}
 newcodes=[r['code'] for r in framework if r['code'] in set(oldheaders[2:])|set(aggregates)]
 assert len(newcodes)==69
 newheaders=['unit code','year']+newcodes
 mapping={code:col(i+1) for i,code in enumerate(newheaders)}
 # Restore the aggregate header columns between GGI and the underlying indicators.
 hr=rows[1];oldnodes={oldcols[''.join(filter(str.isalpha,c.get('r')))]:c for c in hr}
 hstyle=oldnodes['GGI'].get('s','0')
 hr.clear();hr.set('r','2')
 for code in newheaders:
  c=oldnodes.get(code)
  if c is None:c=E.Element(q('c'),s=hstyle);settext(c,code)
  c.set('r',mapping[code]+'2');hr.append(c)
 rowkeys=set();seen=set();index_values={};numeric=0;blanks=0
 for row in rows[2:]:
  rn=row.get('r');nodes={oldcols[''.join(filter(str.isalpha,c.get('r')))]:c for c in row}
  key=(value(nodes['unit code'],shared),int(value(nodes['year'],shared)));assert key not in rowkeys;rowkeys.add(key)
  index_values[key]=value(nodes['GGI'],shared)
  for c in list(row):row.remove(c)
  for code in newheaders:
   c=nodes.get(code)
   if c is None:
    c=E.Element(q('c'),s=nodes['GGI'].get('s','0'))
    k=(*key,code);v=scores.get(k,'n/a')
    if k in scores:seen.add(k)
    if v=='n/a':settext(c,v);blanks+=1
    else:c.set('t','n');E.SubElement(c,q('v')).text=v;numeric+=1
   c.set('r',mapping[code]+rn);row.append(c)
 assert seen==set(scores),f'Source rows outside existing country/year grid: {len(set(scores)-seen)}'
 # The source also contains overall scores. Check them against the retained GGI
 # series, without importing that unrequested aggregation again.
 index_compared=0
 for r in records:
  if r['Aggregation']!='Index':continue
  k=(r['ISO'],int(r['Year']));assert r['Variable']=='Index' and r['Description']=='Index_Score'
  assert math.isclose(float(index_values[k]),float(r['Value']),rel_tol=0,abs_tol=1e-12),(k,index_values[k],r['Value']);index_compared+=1
 data.find(q('dimension')).set('ref',f'A1:BS{len(rows)}')
 merges=data.find(q('mergeCells'))
 if merges is not None:
  for m in merges:
   if m.get('ref')=='A1:AY1':m.set('ref','A1:BS1')
 filt=data.find(q('autoFilter'))
 if filt is not None:filt.set('ref',f'A2:BS{len(rows)}')
 method='GGI overall index scores, dimension scores and category scores are combined with raw indicator time series. Category and dimension values come from GGIndex_data_input.csv (2010-2025). Observation years and original numeric values are retained. Blank source scores are n/a. No rescaling or aggregation applied.'
 settext(rows[0][0],'Observation years as supplied. GGI, dimensions and categories contain aggregate scores; underlying indicators retain their original units.')
 replacements={paths['data']:xml(data)}
 indice=E.fromstring(z.read(paths['indice']));settext(indice.find('.//'+q('c')+'[@r="R2"]'),method);replacements[paths['indice']]=xml(indice)
 comments=E.fromstring(z.read(paths['Comments']))
 notes=[method,'All four dimensions and 16 categories are present as data columns in framework order, alongside GGI and 48 underlying indicators. Existing GGI and indicator observations are unchanged. Continental_Rank and Income_Rank were excluded.']
 for rn,note in enumerate(notes,4):settext(comments.find('.//'+q('c')+f'[@r="A{rn}"]'),note)
 replacements[paths['Comments']]=xml(comments)
 stage=t/'aggregate-update.tmp'
 with zipfile.ZipFile(stage,'w',zipfile.ZIP_DEFLATED) as target:
  for entry in z.infolist():target.writestr(entry,replacements.get(entry.filename,z.read(entry.filename)))
pending=False
try:stage.replace(out)
except PermissionError:pending=True;print('Updated workbook staged; Excel or another application is locking the target.')
mp=p/'mapping.json';m=json.loads(mp.read_text(encoding='utf-8'));m['DataColumns']=newcodes
m['AggregateSource']={'File':src.name,'CountryColumn':'ISO','YearColumn':'Year','ComponentColumn':'Variable','ValueColumn':'Value','AggregationFilter':['Category','Dimension'],'CategoryLevel':'Pillar','DimensionLevel':'Dimension','Join':'Published Variable code; country/year keys','BlankValue':'n/a','ExcludedColumns':['Continental_Rank','Income_Rank'],'IndexRows':'Cross-checked against existing GGI; not re-imported','Rows':len(scores),'NumericValues':numeric,'BlankValues':missing,'ComponentCodes':aggregates,'Guide':None}
m['Notes']=[method,'GGIndex_data_input.csv descriptions are used as supporting evidence for published codes; retain existing framework names and descriptions, including the corrected EE wording.','All original GGI and raw indicator values retained; only Category and Dimension columns added.','Existing country/year rows retained; all source aggregation records map to them.']
mp.write_text(json.dumps(m,ensure_ascii=False,indent=2),encoding='utf-8')
report.update({'aggregate_source':src.name,'aggregate_source_records':len(scores),'aggregate_numeric_values_added':numeric,'aggregate_blank_source_values':missing,'aggregate_countries':len({k[0] for k in scores}),'aggregate_years':sorted({k[1] for k in scores}),'aggregate_components_added':aggregates,'overall_crosschecked':index_compared,'removed_all_na_columns':[],'data_components':newcodes,'notes':[[method],[notes[1]]]+report['notes'][2:],'saving_pending':pending,'validation':'PENDING','verified_numeric_values':None,'verified_missing_cells':None,'represented_metadata_components':'GGI, four dimensions, 16 Category pillars and 48 underlying indicators all present.','year_rule':'All raw indicator observation years (1961-2025) retained. Overall, dimension and category scores cover 2010-2025.'})
report['input_sha256'][src.name]=hashlib.sha256(src.read_bytes()).hexdigest()
rp.write_text(json.dumps(report,indent=2),encoding='utf-8')
print(json.dumps({'numeric_scores_added':numeric,'blank_source_scores':missing,'components_added':len(aggregates),'country_year_rows':len(rowkeys),'overall_crosschecked':index_compared,'saving_pending':pending}))
