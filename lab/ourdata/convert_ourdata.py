"""OURdata-specific conversion. ZIP/XML edits preserve unrelated template parts."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from copy import deepcopy
from decimal import Decimal
import hashlib, json, re
from lxml import etree as E

DIR=Path(__file__).resolve().parent
BASE=DIR/'data-hub_index_scoreboard_template_2025.xlsx'
SOURCE=DIR/'Open-Useful-Reusable Government data Index source.xlsx'
OUT=DIR/(BASE.stem+'_newversion.xlsx')
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG='http://schemas.openxmlformats.org/package/2006/relationships'
CT='http://schemas.openxmlformats.org/package/2006/content-types'
q=lambda x:'{'+NS+'}'+x
sha=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
hashes={p.name:sha(p) for p in (BASE,SOURCE)}
with ZipFile(BASE) as z: parts={n:z.read(n) for n in z.namelist()}
def xml(part): return E.fromstring(parts[part])
changed={}
def save(part,root): changed[part]=E.tostring(root,encoding='utf-8',xml_declaration=True,standalone=True)
book=xml('xl/workbook.xml'); rels=xml('xl/_rels/workbook.xml.rels')
targets={r.get('Id'):r.get('Target').lstrip('/') for r in rels}
paths={s.get('name'):targets[s.get('{'+REL+'}id')] for s in book.find(q('sheets'))}
paths={k:v if v.startswith('xl/') else 'xl/'+v for k,v in paths.items()}
styles=xml('xl/styles.xml'); fills=styles.find(q('fills')); xfs=styles.find(q('cellXfs'))
fill=E.SubElement(fills,q('fill')); p=E.SubElement(fill,q('patternFill'),patternType='solid')
E.SubElement(p,q('fgColor'),rgb='FFC6EFCE'); E.SubElement(p,q('bgColor'),indexed='64')
green=len(fills)-1; fills.set('count',str(len(fills)))
def style(base=0,fill=None,num=None,wrap=True):
 x=deepcopy(xfs[base]); x.set('applyAlignment','1')
 a=x.find(q('alignment'))
 if a is None: a=E.SubElement(x,q('alignment'))
 a.set('vertical','top'); a.set('wrapText','1' if wrap else '0')
 if fill is not None: x.set('fillId',str(fill)); x.set('applyFill','1')
 if num is not None: x.set('numFmtId',str(num)); x.set('applyNumberFormat','1')
 xfs.append(x); xfs.set('count',str(len(xfs))); return len(xfs)-1
plain=style(); number=style(num=2,wrap=False); integer=style(num=1,wrap=False)
greenstyle=style(fill=green)
def colnum(a):
 n=0
 for c in re.match('[A-Z]+',a)[0]: n=n*26+ord(c)-64
 return n
def col(n):
 s=''
 while n: n,r=divmod(n-1,26); s=chr(65+r)+s
 return s
def cell(root,addr,val,sty=None,raw=False):
 sd=root.find(q('sheetData')); rn=int(re.search(r'\d+',addr)[0])
 r=sd.find(f"{q('row')}[@r='{rn}']")
 if r is None:
  r=E.Element(q('row'),r=str(rn)); sd.append(r); sd[:]=sorted(sd,key=lambda x:int(x.get('r')))
 c=r.find(f"{q('c')}[@r='{addr}']")
 if c is None: c=E.SubElement(r,q('c'),r=addr)
 for child in list(c): c.remove(child)
 c.attrib.pop('t',None)
 if sty is not None: c.set('s',str(sty))
 if val is not None:
  if raw or isinstance(val,(int,float)):
   E.SubElement(c,q('v')).text=str(val)
  else:
   c.set('t','inlineStr'); E.SubElement(E.SubElement(c,q('is')),q('t')).text=str(val)
 r[:]=sorted(r,key=lambda x:colnum(x.get('r')))
 return r
def height(root,rn,h):
 root.find(q('sheetData')).find(f"{q('row')}[@r='{rn}']").attrib.update({'ht':str(h),'customHeight':'1'})
def widths(root,values):
 cs=root.find(q('cols'))
 if cs is None:
  cs=E.Element(q('cols')); root.insert(list(root).index(root.find(q('sheetData'))),cs)
 # Replace only widths in populated columns, retaining columns beyond this block.
 old=list(cs)
 for c in old:
  if int(c.get('min'))<=len(values):
   cs.remove(c)
   if int(c.get('max'))>len(values):
    c.set('min',str(len(values)+1)); cs.append(c)
 for i,w in enumerate(values,1): E.SubElement(cs,q('col'),min=str(i),max=str(i),width=str(w),customWidth='1')
 cs[:]=sorted(cs,key=lambda x:int(x.get('min')))
def rowvalues(root,rn,vals,sty=plain):
 for i,v in enumerate(vals,1): cell(root,col(i)+str(rn),v,sty)

REPORT='https://www.oecd.org/en/publications/digital-government-index-and-open-useful-and-re-usable-data-index_6347ec74-en.html'
ANNEX='https://www.oecd.org/en/publications/digital-government-outlook_0496b2bc-en/full-report/digital-governments-at-a-turning-point_0491aad4.html'
JRC='https://composite-indicators.jrc.ec.europa.eu/explorer/indices/ourdata/open-useful-reusable-government-data-index'
METHOD='https://www.oecd.org/en/publications/government-at-a-glance-2025_0efd0bcd-en/full-report/ourdata-index_2eaaccc9.html'
CONTACT='https://www.oecd.org/en/publications/implementing-chile-s-national-digital-identity-strategy_04a67b8b-en/full-report.html'
DATA='https://data-explorer.oecd.org/vis?df[ag]=OECD.GOV.GIP&df[ds]=dsDisseminateFinalDMZ&df[id]=DSD_QDD_GOV_OGD_2025%40DF_GOV_OGD_2025&df[vs]=1.0'
HOME='https://www.oecd.org/en/topics/digital-government.html'
names=['Open, Useful and Re-usable Data (OURdata) Index','Pillar 1. Data availability','Pillar 2. Data accessibility','Pillar 3. Government support to data re-use']
codes=['OURDATA','P1','P2','P3']
descriptions=['Assesses government efforts to establish and implement national open government data policies.',
 'Assesses publication requirements, engagement on data needs and availability of high-value open datasets.',
 'Assesses access to reusable data, data formats and quality, and stakeholder engagement.',
 'Assesses government initiatives to encourage open data reuse, develop skills and monitor impact.']
note='Original index scores. Release/edition: 2026; data year: 2025, as requested. The OECD labels these the 2025 results, published in 2026. Survey policy reference period: 2023-2024. Scores remain on the original 0-1 scale. Only the overall index and three pillars are imported, per guide.txt. See Comments for scope and metadata notes.'

# Read the observed Dati source layout, preserving raw decimal cell text.
with ZipFile(SOURCE) as z:
 ss=E.fromstring(z.read('xl/sharedStrings.xml')) if 'xl/sharedStrings.xml' in z.namelist() else None
 strings=[''.join(x.itertext()) for x in ss] if ss is not None else []
 src=E.fromstring(z.read('xl/worksheets/sheet1.xml'))
 def val(c):
  v=c.find(q('v'))
  if c.get('t')=='s': return strings[int(v.text)]
  if c.get('t')=='inlineStr': return ''.join(c.find(q('is')).itertext())
  return v.text if v is not None else None
 rows={int(r.get('r')):{re.match('[A-Z]+',c.get('r'))[0]:val(c) for c in r} for r in src.find(q('sheetData'))}
assert [rows[1].get(c) for c in 'BCDE']==names[1:]+['Composite score']
records=[]; benchmark=None
for rn,r in rows.items():
 if rn==1 or not r.get('A'): continue
 values={code:r[c] for code,c in zip(codes,'EBCD')}
 for v in values.values(): assert v is not None and 0<=Decimal(v)<=1
 entry={'Country':r['A'],'Year':2025,'Values':values,'SourceRow':rn,'Evidence':{code:f'Dati!{c}{rn}' for code,c in zip(codes,'EBCD')}}
 if r['A']=='OECD': benchmark=entry
 else: records.append(entry)
assert len(records)==41 and benchmark and len({x['Country'] for x in records})==41

s=xml(paths['indice'])
rowvalues(s,2,['OURDATA',names[0],2015,2026,'Irregular','Country',HOME,REPORT,DATA,None,descriptions[0],None,41,'Index','Cecilia.Emilsson@oecd.org',None,None,note,'© OECD 2026. Source publication: '+REPORT])
widths(s,[16,44,15,15,16,16,40,45,45,22,48,20,19,16,35,20,20,70,48]); height(s,1,38); height(s,2,175)
save(paths['indice'],s)
s=xml(paths['developers'])
rowvalues(s,2,['OECD','Organisation for Economic Co-operation and Development','https://www.oecd.org/','International organisation supporting public policy through evidence, analysis and international co-operation.','io'])
widths(s,[16,60,38,65,14]); height(s,2,65); save(paths['developers'],s)
s=xml(paths['levels'])
rowvalues(s,2,['Index',1,'x']); rowvalues(s,3,['Pillar',2,'x']); widths(s,[20,12,12,75]); save(paths['levels'],s)
s=xml(paths['categories'])
for rn in (18,24,33,37): cell(s,f'C{rn}','x',plain)
save(paths['categories'],s)
s=xml(paths['framework'])
for i,code in enumerate(codes):
 vals=[code,names[i],descriptions[i],'Index' if i==0 else 'Pillar',None if i==0 else 'OURDATA',1 if i==0 else i,0,'OECD',None,'OECD',REPORT,1,'OURdata' if i==0 else names[i].split('. ',1)[1],'Score','Score (0-1)',2025,'score',None,0,1,None,None,None,None]
 rowvalues(s,i+2,vals,greenstyle); height(s,i+2,76)
widths(s,[16,48,65,14,16,12,15,15,20,18,46,14,44,18,20,18,16,18,12,12,20,20,20,30]); height(s,1,36)
save(paths['framework'],s)
s=xml(paths['data']); rowvalues(s,2,['unit code','year']+codes)
for i,r in enumerate(records,3):
 cell(s,'A'+str(i),r['Country'],plain); cell(s,'B'+str(i),2025,integer)
 for j,code in enumerate(codes,3): cell(s,col(j)+str(i),r['Values'][code],number,raw=True)
 height(s,i,20)
widths(s,[16,14,17,17,17,17]); s.find(q('dimension')).set('ref','A1:F43')
save(paths['data'],s)

# A supporting Comments sheet records scope and material provenance.
comments=[['Topic','Details','Source'],
 ['Edition and data year','2026 release/edition; 2025 data year. User instruction overrides ReadMe default of using the release year in data. OECD policy reference period is 2023-2024.',REPORT],
 ['Framework scope','guide.txt: blank template; overall index plus three child pillars; no third level. All four new rows are green. Codes P1-P3 are local identifiers reflecting published pillar numbers.','guide.txt'],
 ['Source coverage','41 countries; 164 country scores. The OECD benchmark at Dati!A2:E2 is ignored entirely, as requested.',SOURCE.name],
 ['Historical JRC metadata','JRC page describes the 2019 release (32 entities, 24 indicators). Current coverage and release metadata use OECD 2026 publications and the supplied file instead.',JRC],
 ['Indicator count','indice!L2 left empty: current comparable underlying-indicator count is not established. Historical count 24 is not copied. Three pillars are imported; 146 question-level items in OECD Table C.4 are not treated as an equivalent indicator count.',REPORT],
 ['Contact','Cecilia Emilsson co-ordinated OURdata (2026 working paper acknowledgements). Email verified on an OECD contact page.',CONTACT],
 ['Categories','Analyst classification: SDG16; EC Protecting our democracy, upholding our values; Digital economy and society; Governance. Based on open government data subject matter.',METHOD],
 ['Periodicity','Irregular: documented editions 2015, 2017, 2019, 2023 and 2025 results published in 2026. No assumption of annual publication.',METHOD],
 ['Method and scale','Original scores retained; 0-1, higher is better. Composite values are copied, not recomputed from rounded pillar values.',REPORT],
 ['Template preservation','Unrelated sheets retained. Existing data scaled placeholders include #NAME? and countries!M2 has #N/A; these are template helper errors, not imported scores.',BASE.name],
 ['Source provenance','All country values come from supplied Dati sheet. Published 2025 composite/pillar table also appears in the 2026 Outlook annex.',ANNEX]]
cs=E.Element(q('worksheet'),nsmap={None:NS}); E.SubElement(cs,q('dimension'),ref='A1:G14'); E.SubElement(cs,q('sheetViews')); E.SubElement(cs,q('sheetFormatPr'),defaultRowHeight='20'); E.SubElement(cs,q('sheetData'))
for rn,vals in enumerate(comments,1): rowvalues(cs,rn,vals); height(cs,rn,80 if rn!=1 else 30)
widths(cs,[27,90,64,16,16,16,16])
sheetpath='xl/worksheets/sheet14.xml'; assert sheetpath not in parts
save(sheetpath,cs)
sheets=book.find(q('sheets')); rid='rIdOURDATAComments'
new=E.Element(q('sheet'),name='Comments',sheetId=str(max(int(s.get('sheetId')) for s in sheets)+1)); new.set('{'+REL+'}id',rid)
ix=next(i for i,x in enumerate(sheets) if x.get('name')=='breakdowns'); sheets.insert(ix+1,new)
# Inserting a supporting sheet requires shifting any existing local defined-name indices.
for dn in book.findall('.//'+q('definedName')):
 if dn.get('localSheetId') is not None and int(dn.get('localSheetId'))>ix: dn.set('localSheetId',str(int(dn.get('localSheetId'))+1))
E.SubElement(rels,'{'+PKG+'}Relationship',Id=rid,Type=REL+'/worksheet',Target='worksheets/sheet14.xml')
ct=xml('[Content_Types].xml'); E.SubElement(ct,'{'+CT+'}Override',PartName='/'+sheetpath,ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
save('xl/workbook.xml',book); save('xl/_rels/workbook.xml.rels',rels); save('[Content_Types].xml',ct); save('xl/styles.xml',styles)
with ZipFile(OUT,'w',ZIP_DEFLATED) as z:
 for name,content in parts.items(): z.writestr(name,changed.get(name,content))
 for name,content in changed.items():
  if name not in parts: z.writestr(name,content)
mapping={'SourceFile':SOURCE.name,'BaseFile':BASE.name,'OutputFile':OUT.name,'Guide':'guide.txt','Edition':2026,'DataYear':2025,'Components':[{'Code':code,'SourceColumn':c,'Name':name,'Level':'Index' if i==0 else 'Pillar','Parent':None if i==0 else 'OURDATA'} for i,(code,c,name) in enumerate(zip(codes,'EBCD',names))],'Records':records,'ExcludedRows':{'2':'OECD benchmark ignored per user instruction','38':'Blank separator'},'MetadataSources':[JRC,REPORT,ANNEX,METHOD,CONTACT,HOME,DATA],'InputSHA256':hashes,'ModifiedParts':list(changed)}
(DIR/'mapping.json').write_text(json.dumps(mapping,indent=2),encoding='utf-8')
assert hashes=={p.name:sha(p) for p in (BASE,SOURCE)}
print(json.dumps({'output':str(OUT),'countries':len(records),'scores':len(records)*4,'edition':2026,'dataYear':2025,'modifiedParts':len(changed)}))
