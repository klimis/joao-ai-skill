"""Fresh SDG mapping and exact extraction of normalized source score cells."""
import copy,hashlib,json,math,posixpath,re,zipfile
from pathlib import Path
from collections import Counter
from lxml import etree as E
import openpyxl
from openpyxl.utils import get_column_letter as col
p=Path(__file__).parent;t=p/'tests';t.mkdir(exist_ok=True)
base=next(f for f in p.glob('data-hub*.xlsx') if '_newversion' not in f.stem);src=p/'SDG_database source.xlsx'
b=openpyxl.load_workbook(base,read_only=True,data_only=True);s=openpyxl.load_workbook(src,read_only=True,data_only=True)
fw=[list(r) for r in b['framework'].iter_rows(min_row=1,max_col=24,values_only=True) if r[0]]
old={r[0]:r for r in fw[1:]};oldcodes=set(old)
cb={r[0]:list(r) for r in s['Codebook'].iter_rows(min_row=2,max_col=18,values_only=True) if r[0]}
h=list(next(s['SDR2026 Data'].values));hh=list(next(s['Backdated SDG Index'].values))
normalized={v.split(': ',1)[1]:i for i,v in enumerate(h) if isinstance(v,str) and v.startswith('Normalized Score: ')}
history={v[2:]:i for i,v in enumerate(hh) if isinstance(v,str) and v.startswith('n_sdg')}
assert len(normalized)==len(history)==101 and set(normalized)==set(history)
# This spelling change has the exact same published definition and developer.
assert cb['sdg8_adjgrowi'][16].strip()==old['sdg8_adjgrowthi'][2].strip()
alias={'sdg8_adjgrowi':'sdg8_adjgrowthi'}
target=lambda c:alias.get(c,c)
present={'SDG'}|{f'goal{i}' for i in range(1,18)}|{target(c) for c in cb}
new=[];renames=[];absent=sorted(oldcodes-present)
for sourcecode,m in cb.items():
 code=target(sourcecode)
 if code not in old:
  r=[None]*24;r[:6]=[code,m[7],m[16],'Indicator',f'goal{int(m[1])}',len(fw)]
  fw.append(r);old[code]=r;new.append(code)
 else:r=old[code]
 if r[1]!=m[7]:renames.append({'code':code,'before':r[1],'after':m[7]})
 r[1]=m[7];r[2]=m[16] or r[2];r[4]=f'goal{int(m[1])}'
 r[9]=m[15];r[10]=m[14];r[15]=m[8]
 if sourcecode in normalized:
  r[11]=1;r[13]='Score';r[14]='Normalized score, 0-100; higher values indicate better SDG performance.';r[16]='score';r[17]=None;r[18]=0;r[19]=100
 else:
  # Never label unsupported raw OECD observations as normalized scores.
  r[11]=None;r[13]=None;r[14]=None;r[16]=None;r[17]=None;r[18]=None;r[19]=None
  r[23]='Normalized scores are not provided in the selected source sheets; no values imported.'
for r in fw[1:19]:
 r[11]=1;r[13]='Score';r[14]='Score, 0-100; higher values indicate better SDG performance.';r[15]=2026;r[16]='score';r[18]=0;r[19]=100
for goal in range(1,18):
 siblings=[target(c) for c,m in cb.items() if int(m[1])==goal]
 siblings += [r[0] for r in fw[1:] if r[4]==f'goal{goal}' and r[0] in absent]
 for order,code in enumerate(siblings,1):old[code][5]=order
datacodes=['SDG']+[f'goal{i}' for i in range(1,18)]+[target(c) for c in cb if c in normalized]
assert len(datacodes)==119
lookup={r[3] for r in b['countries'].iter_rows(min_row=2,values_only=True) if r[3]}
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda x:'{'+S+'}'+x
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {r.get('name'):(lambda a:a.lstrip('/') if a.startswith('/') else posixpath.normpath('xl/'+a))(rel[r.get('{'+R+'}id')]) for r in E.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
with zipfile.ZipFile(src) as z:
 paths=parts(z);strings=E.fromstring(z.read('xl/sharedStrings.xml')) if 'xl/sharedStrings.xml' in z.namelist() else []
 def val(c):
  if c is None:return ''
  if c.get('t')=='s':return ''.join(strings[int(c.find(q('v')).text)].itertext())
  if c.get('t')=='inlineStr':return ''.join(c.find(q('is')).itertext())
  v=c.find(q('v'));return v.text if v is not None else ''
 def numeric(v,loc):
  if v.strip().lower() in ['', 'n/a','na','nan','..','null']:return 'n/a'
  assert math.isfinite(float(v)),(loc,v)
  return v
 plans={'SDR2026 Data':{'SDG':h.index('2026 SDG Index Score')}|{f'goal{i}':h.index(f'Goal {i} Score') for i in range(1,18)}|{target(c):i for c,i in normalized.items()},'Backdated SDG Index':{'SDG':hh.index('sdgi_s')}|{f'goal{i}':hh.index(f'goal{i}') for i in range(1,18)}|{target(c):i for c,i in history.items()}}
 records={};evidence=[];excluded=Counter();countrysets={};formulas=0
 for sheet in ['SDR2026 Data','Backdated SDG Index']:
  doc=E.fromstring(z.read(paths[sheet]));countrysets[sheet]=set()
  for row in doc.find(q('sheetData')):
   rn=int(row.get('r'))
   if rn==1:continue
   cells={re.sub(r'\d','',c.get('r')):c for c in row};iso=val(cells.get('A'))
   if not iso:continue
   if not re.fullmatch('[A-Z]{3}',iso):excluded[iso]+=1;continue
   assert iso in lookup,('Unmapped country',iso)
   year=2026 if sheet=='SDR2026 Data' else int(val(cells.get('C')))
   assert (iso,year) not in records,(iso,year)
   values={}
   for code,ci in plans[sheet].items():
    cell=cells.get(col(ci+1));loc=f'{sheet}!{col(ci+1)}{rn}'
    if cell is not None and cell.find(q('f')) is not None:formulas+=1
    v=numeric(val(cell),loc);values[code]=v
   records[(iso,year)]={'Country':iso,'Year':year,'Values':values,'Sheet':sheet,'SourceRow':rn}
   countrysets[sheet].add(iso)
  del doc
assert countrysets['SDR2026 Data']==countrysets['Backdated SDG Index'] and len(countrysets['SDR2026 Data'])==193
assert len(records)==193*27 and {k[1] for k in records}==set(range(2000,2027))
numeric_count=sum(v!='n/a' for r in records.values() for v in r['Values'].values());ranges=[float(v) for r in records.values() for v in r['Values'].values() if v!='n/a']
assert min(ranges)>=0 and max(ranges)<=100.00000000001
notes=['2026 overall and goal scores and 101 normalized indicator scores from SDR2026 Data. Historical overall, goal and normalized indicator scores from Backdated SDG Index, 2000-2025. All 193 country ISO codes joined explicitly.','Raw indicator values, ranks, dashboard colours, trends, regional scores and group aggregates were excluded. Missing score cells are n/a; no raw or stale base values substituted.','22 current indicators lack normalized score columns in both selected sheets; retained in framework but excluded from data. Six absent base components retained in red. Three new components highlighted green.','sdg8_adjgrowi maps to existing sdg8_adjgrowthi: identical developer and exact description support the renamed source code. New agriculture and carbon measures were not conflated with older measures.']
payload={'base':base.name,'source':src.name,'framework':fw,'dataCodes':datacodes,'records':sorted(records.values(),key=lambda r:(-r['Year'],r['Country'])),'new':new,'absent':absent,'comments':[[n] for n in notes],'methodNote':notes[0]+' '+notes[1],'missingNormalized':[target(c) for c in cb if c not in normalized]}
(t/'prepared.json').write_text(json.dumps(payload,ensure_ascii=False),encoding='utf-8')
mapping={'BaseFile':base.name,'SourceFile':src.name,'Guide':None,'Alias':alias,'AliasEvidence':'Exact equality of the adjusted GDP growth index definition and World Bank source.','Plans':{name:{c:col(i+1) for c,i in plan.items()} for name,plan in plans.items()},'DataCodes':datacodes,'NewComponents':new,'MissingComponents':absent,'CurrentWithoutNormalizedScore':payload['missingNormalized'],'RenamedLabels':renames,'Notes':notes}
(p/'mapping.json').write_text(json.dumps(mapping,ensure_ascii=False,indent=2),encoding='utf-8')
report={'Source':src.name,'Base':base.name,'Rows':len(records),'Countries':193,'Years':list(range(2000,2027)),'DataComponents':len(datacodes),'FrameworkComponents':len(fw)-1,'NewComponents':new,'MissingComponents':absent,'CurrentWithoutNormalizedScore':payload['missingNormalized'],'NumericValues':numeric_count,'MissingValues':len(records)*len(datacodes)-numeric_count,'ScoreRange':[min(ranges),max(ranges)],'ExcludedGroupRows':dict(excluded),'CachedFormulaScoreCells':formulas,'Guide':None,'Notes':notes,'InputHashes':{f.name:hashlib.sha256(f.read_bytes()).hexdigest() for f in [base,src]},'Validation':'PENDING'}
(p/'conversion.report.json').write_text(json.dumps(report,indent=2),encoding='utf-8')
print(json.dumps({k:report[k] for k in ['Rows','Countries','DataComponents','FrameworkComponents','NewComponents','MissingComponents','NumericValues','MissingValues','CachedFormulaScoreCells']}))
