import json,zipfile,copy,math,posixpath,re,shutil
from pathlib import Path
from lxml import etree as E
import openpyxl
RUN=Path(__file__).resolve().parent
plan=json.loads((RUN/'edit-plan.json').read_text(encoding='utf-8'))
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
q=lambda s:'{'+N+'}'+s
with zipfile.ZipFile(plan['base']) as z:parts={n:z.read(n) for n in z.namelist()}
cw=openpyxl.load_workbook(RUN/'candidate.xlsx',data_only=False)
book=E.fromstring(parts['xl/workbook.xml'])
rels=E.fromstring(parts['xl/_rels/workbook.xml.rels'])
rid={r.get('Id'):posixpath.normpath('/xl/'+r.get('Target')).lstrip('/') for r in rels}
sp={s.get('name'):rid[s.get('{'+R+'}id')] for s in book.find(q('sheets'))}
trees={sn:E.fromstring(parts[p]) for sn,p in sp.items()}
def getrow(tree,r):
 sd=tree.find(q('sheetData'));rr=sd.find(f'{q("row")}[@r="{r}"]')
 if rr is None:
  rr=E.Element(q('row'),r=str(r));sd.append(rr)
  sd[:]=sorted(sd,key=lambda x:int(x.get('r')))
 return rr
def getcell(tree,addr):
 ri=int(re.search(r'\d+',addr).group());rr=getrow(tree,ri);cc=rr.find(f'{q("c")}[@r="{addr}"]')
 if cc is None:
  cc=E.Element(q('c'),r=addr);rr.append(cc)
  rr[:]=sorted(rr,key=lambda c:openpyxl.utils.cell.coordinate_from_string(c.get('r'))[0] if False else openpyxl.utils.column_index_from_string(re.match('[A-Z]+',c.get('r')).group()))
 return cc
def assign(tree,addr,value,formula=False):
 c=getcell(tree,addr)
 for child in list(c):
  if child.tag in [q('f'),q('v'),q('is')]:c.remove(child)
 c.attrib.pop('t',None)
 if value is None:return
 if formula:
  E.SubElement(c,q('f')).text=value.lstrip('=')
  if addr=='M2':c.set('t','str');E.SubElement(c,q('v')).text=''
 elif isinstance(value,(int,float)) and not isinstance(value,bool):E.SubElement(c,q('v')).text=str(value)
 elif isinstance(value,bool):c.set('t','b');E.SubElement(c,q('v')).text=str(int(value))
 else:
  c.set('t','inlineStr');t=E.SubElement(E.SubElement(c,q('is')),q('t'));t.text=str(value)
  if str(value)!=str(value).strip():t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
def transfer(sn,addr,wanted):
 value=cw[sn][addr].value
 if isinstance(wanted,dict):assert value==wanted['formula'];assign(trees[sn],addr,value,True)
 elif wanted is None:
  assert value in [None,'='];assign(trees[sn],addr,None)
 else:assert value==wanted,(sn,addr,value,wanted);assign(trees[sn],addr,value)
for sn,edits in plan['edits'].items():
 if sn=='Comments':
  for row in list(trees[sn].find(q('sheetData'))):
   if int(row.get('r'))>=3:trees[sn].find(q('sheetData')).remove(row)
 for addr,wanted in edits.items():transfer(sn,addr,wanted)
data=trees['data']
for row in data.find(q('sheetData')):
 if int(row.get('r'))>=3:
  for cell in row:
   for child in list(cell):
    if child.tag in [q('v'),q('f'),q('is')]:cell.remove(child)
   cell.attrib.pop('t',None)
for ri,values in enumerate(plan['rows'],3):
 for ci,wanted in enumerate(values,1):
  addr=f'{openpyxl.utils.get_column_letter(ci)}{ri}';value=cw['data'][addr].value
  assert value==wanted,(addr,value,wanted)
  assign(data,addr,value)
  template=getcell(data,f'{openpyxl.utils.get_column_letter(ci)}3')
  cell=getcell(data,addr)
  if template.get('s'):cell.set('s',template.get('s'))
data.find(q('dimension')).set('ref','A1:Y547')
# Preserve the native styles, full annotations, validations, custom XML and drawings.
comments=trees['Comments'];mc=comments.find(q('mergeCells'))
if mc is None:mc=E.SubElement(comments,q('mergeCells'))
for ri,note in enumerate(plan['notes'],4):
 E.SubElement(mc,q('mergeCell'),ref=f'A{ri}:H{ri}')
 getrow(comments,ri).set('ht',str(18*math.ceil(len(note)/85)+12));getrow(comments,ri).set('customHeight','1')
 cell=getcell(comments,f'A{ri}');cell.set('s',getcell(comments,'A2').get('s','0'))
mc.set('count',str(len(mc)))
comments.find(q('dimension')).set('ref',f'A1:S{len(plan["notes"])+3}')
# mergeCells must precede page settings.
comments.remove(mc)
insert_before=['phoneticPr','conditionalFormatting','dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','drawing','legacyDrawing','extLst']
idx=next((i for i,c in enumerate(comments) if E.QName(c).localname in insert_before),len(comments));comments.insert(idx,mc)
# Fit the new notes without changing unrelated columns.
cols=trees['framework'].find(q('cols'))
target=E.Element(q('col'),min='24',max='24',width='54',customWidth='1')
for col in list(cols):
 lo=int(col.get('min'));hi=int(col.get('max'))
 if lo<=24<=hi:
  if lo<24:col.set('max','23')
  else:cols.remove(col)
  if hi>24:
   after=copy.deepcopy(col);after.set('min','25');after.set('max',str(hi));cols.append(after)
cols.append(target);cols[:]=sorted(cols,key=lambda c:int(c.get('min')))
# Fit the corrected email in its existing metadata field.
icols=trees['indice'].find(q('cols'))
for col in list(icols):
 lo=int(col.get('min'));hi=int(col.get('max'))
 if lo<=15<=hi:
  if lo<15:col.set('max','14')
  else:icols.remove(col)
  if hi>15:
   after=copy.deepcopy(col);after.set('min','16');after.set('max',str(hi));icols.append(after)
icols.append(E.Element(q('col'),min='15',max='15',width='48',customWidth='1'))
icols[:]=sorted(icols,key=lambda c:int(c.get('min')))
# Update display text and the existing native hyperlink target together.
rp=posixpath.dirname(sp['indice'])+'/_rels/'+posixpath.basename(sp['indice'])+'.rels'
ir=E.fromstring(parts[rp]);links={r.get('Id'):r for r in ir}
for h in trees['indice'].find(q('hyperlinks')):
 if h.get('ref') in plan['links']:links[h.get('{'+R+'}id')].set('Target',plan['links'][h.get('ref')])
parts[rp]=E.tostring(ir,xml_declaration=True,encoding='UTF-8',standalone=True)
for name,text in {'indicators':'framework!$A$2:$A$44','levels':'levels!$A$2:$A$4'}.items():
 for dn in book.find(q('definedNames')):
  if dn.get('name')==name:dn.text=text
calc=book.find(q('calcPr'))
if calc is None:calc=E.SubElement(book,q('calcPr'))
calc.attrib.update({'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1','forceFullCalc':'1'})
# Refresh caches of retained direct-link examples for the first new data row.
for addr,saddr in [('C2','C2'),('D2','D2'),('A3','A3'),('B3','B3')]:
 c=getcell(trees['data scaled'],addr);v=c.find(q('v'))
 if v is None:v=E.SubElement(c,q('v'))
 value=cw['data'][saddr].value;v.text=str(value)
 if isinstance(value,str):c.set('t','str')
 else:c.attrib.pop('t',None)
for sn,t in trees.items():parts[sp[sn]]=E.tostring(t,xml_declaration=True,encoding='UTF-8',standalone=True)
parts['xl/workbook.xml']=E.tostring(book,xml_declaration=True,encoding='UTF-8',standalone=True)
prepared=RUN/'prepared.xlsx'
with zipfile.ZipFile(prepared,'w',zipfile.ZIP_DEFLATED) as z:
 for n,b in parts.items():z.writestr(n,b)
with zipfile.ZipFile(prepared) as z:assert z.testzip() is None
rw=openpyxl.load_workbook(prepared,data_only=False)
assert rw['data']['B3'].value==2026
assert rw['data scaled']['C3'].value is None
dest=RUN.parents[1]/'export_newversion.xlsx'
if dest.exists():
 (RUN/'previous').mkdir(exist_ok=True);shutil.copy2(dest,RUN/'previous'/dest.name)
shutil.copy2(prepared,dest)
print('Saved',dest)
