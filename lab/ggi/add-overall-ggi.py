"""Add the explicitly supplied GGI overall series and remove all-n/a columns.

Native XML edit: the full-size spreadsheet engine previously exceeded its heap.
Uses typed readers for inspection and exact source numeric XML literals for data.
"""
import copy,csv,hashlib,json,math,posixpath,shutil,zipfile
from collections import Counter
from pathlib import Path
from lxml import etree as E
import openpyxl

p=Path(__file__).parent;t=p/'tests';t.mkdir(exist_ok=True)
reportpath=p/'conversion.report.json';report=json.loads(reportpath.read_text(encoding='utf-8'))
base=p/next(n for n in report['input_sha256'] if n.endswith('.xlsx'))
out=p/report['output'];source=p/'GGIndex_data-overall-only.xlsx'
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda s:'{'+S+'}'+s
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {s.get('name'):(lambda a:a.lstrip('/') if a.startswith('/') else posixpath.normpath('xl/'+a))(rel[s.get('{'+R+'}id')]) for s in E.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
def col(n):
 s=''
 while n:n,r=divmod(n-1,26);s=chr(65+r)+s
 return s
def text(c,shared):
 if c is None:return ''
 if c.get('t')=='s':return ''.join(shared[int(c.find(q('v')).text)].itertext())
 if c.get('t')=='inlineStr':return ''.join(c.find(q('is')).itertext())
 v=c.find(q('v'));return v.text if v is not None else ''
def settext(c,v):
 for ch in list(c):c.remove(ch)
 c.set('t','inlineStr');E.SubElement(E.SubElement(c,q('is')),q('t')).text=v
def xml(n):return E.tostring(n,encoding='UTF-8',xml_declaration=True,standalone=True)

sw=openpyxl.load_workbook(source,read_only=True,data_only=False)
assert sw.sheetnames==['GGIndex_data']
sr=list(sw.active.values);assert list(sr[0])==['Variable','Description','ISO','Value','Aggregation','Year','Country','Continent','Sub-region','Intermediate region','Development','IncomeLevel','HDI','Continental_Rank','Income_Rank']
overall={}
for rn,row in enumerate(sr[1:],2):
 variable,description,iso,value,aggregation,year=row[:6]
 assert (variable,description,aggregation)==('Index','Index_Score','Index')
 assert isinstance(value,(int,float)) and math.isfinite(value) and isinstance(year,int)
 assert (iso,year) not in overall
 overall[(iso,year)]=(value,rn)
with zipfile.ZipFile(source) as z:
 srcroot=E.fromstring(z.read(parts(z)['GGIndex_data']))
 literals={int(r.get('r')):r.find(q('c')+'[@r="D'+r.get('r')+'"]/'+q('v')).text for r in srcroot.find(q('sheetData')) if int(r.get('r'))>1}
assert len(overall)==2624
snapshot=t/'before-overall.xlsx'
if snapshot.exists():
 assert hashlib.sha256(snapshot.read_bytes()).digest()==hashlib.sha256(out.read_bytes()).digest(),'Workbook changed since the review snapshot'
else:shutil.copy2(out,snapshot)
with zipfile.ZipFile(snapshot) as z,zipfile.ZipFile(base) as b:
 paths=parts(z);bp=parts(b)
 shared=E.fromstring(z.read('xl/sharedStrings.xml')) if 'xl/sharedStrings.xml' in z.namelist() else []
 data=E.fromstring(z.read(paths['data']));sd=data.find(q('sheetData'));rows=list(sd)
 header=rows[1];oldcodes=[text(c,shared) for c in header]
 assert oldcodes[:3]==['unit code','year','GGI']
 byoldcol={col(i+1):code for i,code in enumerate(oldcodes)}
 rowkeys=set();filled=0
 for r in rows[2:]:
  cells={''.join(filter(str.isalpha,c.get('r'))):c for c in r}
  iso=text(cells['A'],shared);year=int(text(cells['B'],shared));key=(iso,year)
  assert key not in rowkeys;rowkeys.add(key)
  if key in overall:
   c=cells['C'];assert text(c,shared).lower()=='n/a','Existing GGI observation would be overwritten'
   for child in list(c):c.remove(child)
   c.set('t','n');E.SubElement(c,q('v')).text=literals[overall[key][1]];filled+=1
 assert set(overall)<=rowkeys,sorted(set(overall)-rowkeys)
 nonmissing=set()
 for r in rows[2:]:
  for c in r:
   code=byoldcol[''.join(filter(str.isalpha,c.get('r')))]
   if code not in ['unit code','year'] and text(c,shared).strip().lower()!='n/a':nonmissing.add(code)
 removed=[c for c in oldcodes[2:] if c not in nonmissing]
 assert len(removed)==20 and 'GGI' not in removed
 kept=[c for c in oldcodes if c not in removed];newcols={c:col(i+1) for i,c in enumerate(kept)}
 for r in rows[1:]:
  rn=r.get('r')
  for c in list(r):
   code=byoldcol[''.join(filter(str.isalpha,c.get('r')))]
   if code in removed:r.remove(c)
   else:c.set('r',newcols[code]+rn)
 data.find(q('dimension')).set('ref',f'A1:{col(len(kept))}{len(rows)}')
 method='Overall GGI scores from GGIndex_data-overall-only.xlsx (2010-2025), plus raw indicator time series from indicator_data_small.csv and metadata from indicator_definition.csv. Year denotes observation year. No rescaling or aggregation applied. Columns containing only n/a were removed.'
 note=sd[0].find(q('c'));settext(note,'Observation years as supplied. GGI contains overall index scores; underlying indicators retain their original units.')
 # Trim ranges whose final column changed; do not shift country/year keys.
 merges=data.find(q('mergeCells'))
 if merges is not None:
  for m in merges:
   if m.get('ref')=='A1:BS1':m.set('ref',f'A1:{col(len(kept))}1')
 filt=data.find(q('autoFilter'))
 if filt is not None:filt.set('ref',f'A2:{col(len(kept))}{len(rows)}')
 replacements={paths['data']:xml(data)}
 fw=E.fromstring(z.read(paths['framework']));origfw=E.fromstring(b.read(bp['framework']))
 rootrow=fw.find(q('sheetData')+'/'+q('row')+'[@r="2"]');basecells={c.get('r'):c for c in origfw.find(q('sheetData')+'/'+q('row')+'[@r="2"]')}
 for c in rootrow:
  original=basecells.get(c.get('r'))
  c.set('s',original.get('s','0') if original is not None else '0')
 # Latest observation year now supported by the overall source.
 yearcell=rootrow.find(q('c')+'[@r="P2"]');settext(yearcell,str(max(k[1] for k in overall)))
 replacements[paths['framework']]=xml(fw)
 indice=E.fromstring(z.read(paths['indice']));settext(indice.find('.//'+q('c')+'[@r="R2"]'),method);replacements[paths['indice']]=xml(indice)
 comments=E.fromstring(z.read(paths['Comments']))
 notes=[method,'GGI is present in the overall source and has normal framework formatting. Four dimensions and 16 pillars remain in the framework, but their all-n/a data columns were removed. All 48 raw indicator columns are retained.']
 for rn,value in enumerate(notes,4):settext(comments.find('.//'+q('c')+f'[@r="A{rn}"]'),value)
 replacements[paths['Comments']]=xml(comments)
 stage=t/'overall-update.tmp'
 with zipfile.ZipFile(stage,'w',zipfile.ZIP_DEFLATED) as target:
  for entry in z.infolist():target.writestr(entry,replacements.get(entry.filename,z.read(entry.filename)))
saving_pending=False
try:stage.replace(out)
except PermissionError:saving_pending=True;print('Updated workbook staged; target is locked by another application.')
mappingpath=p/'mapping.json';mapping=json.loads(mappingpath.read_text(encoding='utf-8'))
mapping['DataColumns']=kept[2:]
mapping['OverallSource']={'File':source.name,'Sheet':'GGIndex_data','HeaderRow':1,'CountryColumn':'ISO','YearColumn':'Year','ValueColumn':'Value','Component':'GGI','Filter':{'Variable':'Index','Description':'Index_Score','Aggregation':'Index'},'ExcludedColumns':['Continental_Rank','Income_Rank'],'Rows':len(overall),'Evidence':'Published Index / Index_Score / Index rows support mapping to the existing GGI root.'}
mapping['Notes']=[method,'Retain all 48 original raw indicator columns and values. Remove only data columns whose observations are all n/a. Preserve their framework rows.','Definition Category and Dimension identify framework parents even when no aggregate values are supplied.','CSV Imputed and Corrected flags are retained in the source audit, not used as breakdowns.']
mappingpath.write_text(json.dumps(mapping,ensure_ascii=False,indent=2),encoding='utf-8')
report.update({'overall_source':source.name,'overall_values_added':filled,'overall_countries':len({k[0] for k in overall}),'overall_years':sorted({k[1] for k in overall}),'removed_all_na_columns':removed,'data_components':kept[2:],'missing_components':[],'notes':[[method],[notes[1]]]+report['notes'][2:],'validation':'PENDING','verified_numeric_values':None,'verified_missing_cells':None,'represented_metadata_components':'GGI overall source plus 48 indicators, 16 Category pillars and four named dimensions.','export_method':'Native template XML update after full-size spreadsheet engine exceeded heap; numeric source literals preserved.'})
report['input_sha256'][source.name]=hashlib.sha256(source.read_bytes()).hexdigest()
report['saving_pending']=saving_pending
reportpath.write_text(json.dumps(report,indent=2),encoding='utf-8')
print(json.dumps({'overall_values_added':filled,'removed':removed,'retained_data_components':len(kept)-2,'rows':len(rowkeys)}))
