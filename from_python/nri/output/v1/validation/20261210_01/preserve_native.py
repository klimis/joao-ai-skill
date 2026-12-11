import json,zipfile,copy,math,posixpath,re,shutil
from pathlib import Path
from lxml import etree as E
import openpyxl
RUN=Path(__file__).resolve().parent;p=json.loads((RUN/'edit-plan.json').read_text(encoding='utf-8'))
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';P='http://schemas.openxmlformats.org/package/2006/relationships';q=lambda t:'{'+N+'}'+t
with zipfile.ZipFile(p['base']) as z:parts={n:z.read(n) for n in z.namelist()}
bw=openpyxl.load_workbook(p['base']);cw=openpyxl.load_workbook(RUN/'candidate.xlsx',data_only=False)
book=E.fromstring(parts['xl/workbook.xml']);rels=E.fromstring(parts['xl/_rels/workbook.xml.rels'])
ids={r.get('Id'):posixpath.normpath('/xl/'+r.get('Target')).lstrip('/') for r in rels}
paths={s.get('name'):ids[s.get('{'+R+'}id')] for s in book.find(q('sheets'))};trees={s:E.fromstring(parts[f]) for s,f in paths.items()}
def getrow(t,r):
 sd=t.find(q('sheetData'));row=sd.find(f'{q("row")}[@r="{r}"]')
 if row is None:
  row=E.SubElement(sd,q('row'),r=str(r));sd[:]=sorted(sd,key=lambda c:int(c.get('r')))
 return row
def getcell(t,addr):
 row=getrow(t,int(re.search(r'\d+',addr).group()));c=row.find(f'{q("c")}[@r="{addr}"]')
 if c is None:
  c=E.SubElement(row,q('c'),r=addr)
  row[:]=sorted(row,key=lambda x:openpyxl.utils.column_index_from_string(re.match('[A-Z]+',x.get('r')).group()))
 return c
def put(t,addr,value,formula=False):
 c=getcell(t,addr)
 for child in list(c):
  if child.tag in [q('f'),q('v'),q('is')]:c.remove(child)
 c.attrib.pop('t',None)
 if value is None:return c
 if formula:
  E.SubElement(c,q('f')).text=value.lstrip('=')
  if addr=='M2':c.set('t','str');E.SubElement(c,q('v')).text=''
 elif isinstance(value,(int,float)):E.SubElement(c,q('v')).text=str(value)
 else:
  c.set('t','inlineStr');text=E.SubElement(E.SubElement(c,q('is')),q('t'));text.text=str(value)
  if value!=str(value).strip():text.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
 return c
def replace_body(sn,rows,start,template_by_code=False):
 t=trees[sn];sd=t.find(q('sheetData'));oldrows={int(r.get('r')):copy.deepcopy(r) for r in sd}
 bycode={str(bw[sn].cell(r,1).value):oldrows.get(r) for r in range(start,bw[sn].max_row+1) if bw[sn].cell(r,1).value is not None}
 for row in list(sd):
  if int(row.get('r'))>=start:sd.remove(row)
 for ri,values in enumerate(rows,start):
  template=bycode.get(str(values[0])) if template_by_code else oldrows.get(3 if sn=='data' and ri>2 else start)
  if template is None:template=oldrows[19 if sn=='framework' else start]
  row=E.Element(q('row'),**{k:v for k,v in template.attrib.items() if k!='r'},r=str(ri));sd.append(row)
  styles={re.match('[A-Z]+',c.get('r')).group():c.get('s') for c in template}
  for ci,value in enumerate(values,1):
   letter=openpyxl.utils.get_column_letter(ci);addr=f'{letter}{ri}'
   authored=cw[sn][addr].value;assert authored==value,(sn,addr,authored,value)
   c=put(t,addr,authored);style=styles.get(letter,styles.get('C'))
   if style:c.set('s',style)
  if sn=='framework':
   height=max(float(row.get('ht','15')),15*math.ceil(max(len(str(values[1] or ''))/43,len(str(values[2] or ''))/55))+4)
   row.set('ht',str(height));row.set('customHeight','1')
 t.find(q('dimension')).set('ref',f'A1:{openpyxl.utils.get_column_letter(len(rows[0]))}{start+len(rows)-1}')
native_styles={(sn,addr):getcell(trees[sn],addr).get('s','0') for sn,addr in [('data','C2'),('data','C3'),('Comments','A2'),('indice','H2')]}
replace_body('framework',p['framework'],2,True)
replace_body('data',[['unit code','year',*[f[0] for f in p['framework']]],*p['rows']],2)
# Extend data styles from native header/detail cells, retaining numeric precision.
data=trees['data']
for ri in range(2,len(p['rows'])+3):
 for ci in range(3,73):
  c=getcell(data,f'{openpyxl.utils.get_column_letter(ci)}{ri}');c.set('s',native_styles[('data','C2' if ri==2 else 'C3')])
# Add green styles only for new framework definitions, keeping the native style table.
styles=E.fromstring(parts['xl/styles.xml']);fills=styles.find(q('fills'));green=len(fills)
fill=E.SubElement(fills,q('fill'));pattern=E.SubElement(fill,q('patternFill'),patternType='solid');E.SubElement(pattern,q('fgColor'),rgb='FFC6EFCE');E.SubElement(pattern,q('bgColor'),indexed='64');fills.set('count',str(len(fills)))
xfs=styles.find(q('cellXfs'));stylemap={}
numeric_style=len(xfs);number_xf=copy.deepcopy(xfs[int(native_styles[('data','C3')])]);number_xf.set('numFmtId','2');number_xf.set('applyNumberFormat','1');xfs.append(number_xf)
for ri in range(3,len(p['rows'])+3):
 for ci in range(3,73):getcell(trees['data'],f'{openpyxl.utils.get_column_letter(ci)}{ri}').set('s',str(numeric_style))
for ri,f in enumerate(p['framework'],2):
 if f[0] in p['new_codes']:
  for c in getrow(trees['framework'],ri):
   original=int(c.get('s','0'))
   if original not in stylemap:
    xf=copy.deepcopy(xfs[original]);xf.set('fillId',str(green));xf.set('applyFill','1');stylemap[original]=len(xfs);xfs.append(xf)
   c.set('s',str(stylemap[original]))
xfs.set('count',str(len(xfs)));parts['xl/styles.xml']=E.tostring(styles,xml_declaration=True,encoding='UTF-8',standalone=True)
for sn,edits in p['edits'].items():
 for addr,wanted in edits.items():
  value=cw[sn][addr].value
  if isinstance(wanted,dict):assert value==wanted['formula'];put(trees[sn],addr,value,True)
  elif wanted is None:assert value in [None,'='];put(trees[sn],addr,None)
  else:assert value==wanted;put(trees[sn],addr,value)
assert cw['indice']['K2'].value==p['protected_description'];put(trees['indice'],'K2',p['protected_description'])
c=trees['Comments'];sd=c.find(q('sheetData'))
for row in list(sd):
 if int(row.get('r'))>=3:sd.remove(row)
mc=c.find(q('mergeCells'))
if mc is None:mc=E.Element(q('mergeCells'))
else:c.remove(mc)
for merge in list(mc):
 if int(re.search(r'\d+',merge.get('ref')).group())>=3:mc.remove(merge)
for ri,note in enumerate(p['notes'],4):
 assert cw['Comments'].cell(ri,1).value==note
 cell=put(c,f'A{ri}',note);cell.set('s',native_styles[('Comments','A2')]);row=getrow(c,ri);row.set('ht',str(18*math.ceil(len(note)/85)+12));row.set('customHeight','1')
 E.SubElement(mc,q('mergeCell'),ref=f'A{ri}:H{ri}')
mc.set('count',str(len(mc)));idx=next((i for i,x in enumerate(c) if E.QName(x).localname in ['phoneticPr','conditionalFormatting','dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','drawing','legacyDrawing','extLst']),len(c));c.insert(idx,mc)
c.find(q('dimension')).set('ref',f'A1:S{len(p["notes"])+3}')
def width(sn,lo,hi,value):
 cols=trees[sn].find(q('cols'))
 for col in list(cols):
  a=int(col.get('min'));b=int(col.get('max'))
  if b<lo or a>hi:continue
  cols.remove(col)
  if a<lo:before=copy.deepcopy(col);before.set('max',str(lo-1));cols.append(before)
  if b>hi:after=copy.deepcopy(col);after.set('min',str(hi+1));cols.append(after)
 cols.append(E.Element(q('col'),min=str(lo),max=str(hi),width=str(value),customWidth='1'));cols[:]=sorted(cols,key=lambda x:int(x.get('min')))
width('framework',21,21,54);width('data',3,72,16)
# Maintain native URL relationships and add a JRC-audit relationship in schema order.
rp=posixpath.dirname(paths['indice'])+'/_rels/'+posixpath.basename(paths['indice'])+'.rels';ir=E.fromstring(parts[rp]);linkids={r.get('Id'):r for r in ir};hs=trees['indice'].find(q('hyperlinks'))
for addr,target in p['links'].items():
 h=hs.find(f'{q("hyperlink")}[@ref="{addr}"]')
 if h is None:
  ident='rId'+str(1+max([int(re.search(r'\d+$',r).group()) for r in linkids if re.search(r'\d+$',r)] or [0]));rel=E.SubElement(ir,'{'+P+'}Relationship',Id=ident,Type=R+'/hyperlink',TargetMode='External',Target=target);linkids[ident]=rel
  h=E.SubElement(hs,q('hyperlink'),ref=addr);h.set('{'+R+'}id',ident);getcell(trees['indice'],addr).set('s',native_styles[('indice','H2')])
 else:linkids[h.get('{'+R+'}id')].set('Target',target)
parts[rp]=E.tostring(ir,xml_declaration=True,encoding='UTF-8',standalone=True)
for dn in book.find(q('definedNames')):
 if dn.get('name')=='indicators':dn.text='framework!$A$2:$A$71'
 if dn.get('name')=='levels':dn.text='levels!$A$2:$A$5'
calc=book.find(q('calcPr'));calc.attrib.update({'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1','forceFullCalc':'1'})
for addr,saddr in [('C2','C2'),('D2','D2'),('A3','A3'),('B3','B3')]:
 cell=getcell(trees['data scaled'],addr);v=cell.find(q('v'))
 if v is None:v=E.SubElement(cell,q('v'))
 value=cw['data'][saddr].value;v.text=str(value)
 if isinstance(value,str):cell.set('t','str')
 else:cell.attrib.pop('t',None)
for sn,t in trees.items():parts[paths[sn]]=E.tostring(t,xml_declaration=True,encoding='UTF-8',standalone=True)
parts['xl/workbook.xml']=E.tostring(book,xml_declaration=True,encoding='UTF-8',standalone=True)
prepared=RUN/'prepared.xlsx'
with zipfile.ZipFile(prepared,'w',zipfile.ZIP_DEFLATED) as z:
 for name,data in parts.items():z.writestr(name,data)
with zipfile.ZipFile(prepared) as z:assert z.testzip() is None
rw=openpyxl.load_workbook(prepared);assert rw['indice']['K2'].value==p['protected_description'];assert rw['framework']['A71'].value is not None
assert rw['indice']['D2'].value==2025 and rw['indice']['L2'].value==53 and rw['indice']['M2'].value==127
assert [list(r) for r in rw['framework'].iter_rows(min_row=2,max_row=71,max_col=21,values_only=True)]==p['framework']
assert [list(r) for r in rw['data'].iter_rows(min_row=3,max_row=129,max_col=72,values_only=True)]==p['rows']
dest=RUN.parents[1]/'export_newversion.xlsx'
if dest.exists():(RUN/'previous').mkdir(exist_ok=True);shutil.copy2(dest,RUN/'previous'/dest.name)
shutil.copy2(prepared,dest);print('Saved',dest)
