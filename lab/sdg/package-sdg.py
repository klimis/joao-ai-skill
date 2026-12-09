"""Package authored metadata and exact numeric score literals into the base."""
import copy,json,posixpath,zipfile,math,re,itertools
from pathlib import Path
from lxml import etree as E
p=Path(__file__).parent;t=p/'tests';cfg=json.loads((t/'prepared.json').read_text(encoding='utf-8'));base=p/cfg['base'];out=base.with_stem(base.stem+'_newversion')
assert not out.exists(),out
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda s:'{'+S+'}'+s
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {s.get('name'):(lambda a:a.lstrip('/') if a.startswith('/') else posixpath.normpath('xl/'+a))(rel[s.get('{'+R+'}id')]) for s in E.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
def col(n):
 s=''
 while n:n,r=divmod(n-1,26);s=chr(65+r)+s
 return s
def xml(n):return E.tostring(n,encoding='UTF-8',xml_declaration=True,standalone=True)
def textcell(ref,v,style):
 c=E.Element(q('c'),r=ref,s=str(style))
 if isinstance(v,(int,float)):c.set('t','n');E.SubElement(c,q('v')).text=str(v)
 elif v is not None:c.set('t','inlineStr');E.SubElement(E.SubElement(c,q('is')),q('t')).text=str(v)
 return c
with zipfile.ZipFile(base) as b,zipfile.ZipFile(t/'authored.xlsx') as a:
 bp,ap=parts(b),parts(a);replacements={};styles=E.fromstring(b.read('xl/styles.xml'));fills=styles.find(q('fills'));xfs=styles.find(q('cellXfs'));cache={}
 shared=E.fromstring(a.read('xl/sharedStrings.xml')) if 'xl/sharedStrings.xml' in a.namelist() else []
 def authored(name):
  doc=E.fromstring(a.read(ap[name]))
  for c in doc.findall('.//'+q('c')):
   if c.get('t')=='s':
    si=shared[int(c.find(q('v')).text)];c.remove(c.find(q('v')));c.set('t','inlineStr');ins=E.SubElement(c,q('is'))
    for ch in si:ins.append(copy.deepcopy(ch))
  return doc
 def style(old,fill=None,wrap=None,general=False):
  key=(str(old),fill,wrap,general)
  if key in cache:return cache[key]
  xf=copy.deepcopy(xfs[int(old)])
  if fill:
   fid=next((i for i,f in enumerate(fills) if f.find(q('patternFill')+'/'+q('fgColor')) is not None and f.find(q('patternFill')+'/'+q('fgColor')).get('rgb')==fill),None)
   if fid is None:
    f=E.SubElement(fills,q('fill'));pat=E.SubElement(f,q('patternFill'),patternType='solid');E.SubElement(pat,q('fgColor'),rgb=fill);E.SubElement(pat,q('bgColor'),indexed='64');fid=len(fills)-1
   xf.set('fillId',str(fid));xf.set('applyFill','1')
  if wrap is not None:
   al=xf.find(q('alignment'))
   if al is None:al=E.SubElement(xf,q('alignment'))
   al.set('wrapText','1' if wrap else '0');al.set('vertical','center');xf.set('applyAlignment','1')
  if general:xf.set('numFmtId','0');xf.set('applyNumberFormat','1')
  xfs.append(xf);cache[key]=str(len(xfs)-1);return cache[key]
 # Framework values come from the Artifact Tool-authored sheet. Preserve base
 # styles and row-keyed comments/validations; append genuinely new components.
 fw=E.fromstring(b.read(bp['framework']));sd=fw.find(q('sheetData'));origrows={int(r.get('r')):r for r in sd};incoming=authored('framework').find(q('sheetData'))
 for rn,row in enumerate(incoming,1):
  prototype=origrows.get(rn)
  if prototype is None or len(prototype)<2:prototype=origrows[20]
  oldcells={c.get('r').rstrip('0123456789'):c for c in prototype}
  for c in row:
   letter=c.get('r').rstrip('0123456789');c.set('s',oldcells.get(letter,prototype[1]).get('s','0'))
  row.attrib.update({k:v for k,v in prototype.attrib.items() if k!='r'})
  if rn>1:
   code=cfg['framework'][rn-1][0];fill='FFC6EFCE' if code in cfg['new'] else 'FFFFC7CE' if code in cfg['absent'] else None
   # Materialize all 24 fields so comparison fills cover the entire record.
   byletter={c.get('r').rstrip('0123456789'):c for c in row}
   for ci in range(1,25):
    letter=col(ci);c=byletter.get(letter)
    if c is None:c=textcell(f'{letter}{rn}',None,oldcells.get(letter,prototype[1]).get('s','0'));row.append(c)
    if fill:c.set('s',style(c.get('s'),fill=fill))
    if letter in ['B','C','N','O','X']:c.set('s',style(c.get('s'),wrap=True))
   ordered=sorted(list(row),key=lambda c:(len(c.get('r').rstrip('0123456789')),c.get('r')))
   for c in list(row):row.remove(c)
   row.extend(ordered)
   description=cfg['framework'][rn-1][2] or ''
   row.set('ht',str(max(60,min(420,math.ceil(len(description)/75)*14+8))));row.set('customHeight','1')
 fw.replace(sd,incoming);fw.find(q('dimension')).set('ref',f'A1:X{len(cfg["framework"])}')
 fwcols=fw.find(q('cols'))
 for c in list(fwcols):
  if int(c.get('min'))==1:
   if int(c.get('max'))==1:fwcols.remove(c)
   else:c.set('min','2')
 fwcols.insert(0,E.Element(q('col'),min='1',max='1',width='26',customWidth='1'))
 replacements[bp['framework']]=xml(fw)
 print('Framework packaged',flush=True)
 # Rebuild the score table, retaining exact numeric strings from source XML.
 # Trim the old data body before DOM parsing. Unlinking the original huge
 # sheetData tree triggers prohibitively slow namespace reconciliation in lxml.
 raw=b.read(bp['data']);opening=re.search(rb'<sheetData\b[^>]*>',raw);ending=raw.index(b'</sheetData>',opening.end())
 firstrows=b''.join(m.group() for m in itertools.islice(re.finditer(rb'<row\b[^>]*>.*?</row>',raw[opening.end():ending],re.S),3))
 tiny=raw[:opening.end()]+firstrows+raw[ending:];data=E.fromstring(tiny);del raw,tiny
 sd=data.find(q('sheetData'))
 oldcells={c.get('r'):c for row in list(sd)[:3] for c in row}
 body=E.Element(q('sheetData'));lastcol=col(len(cfg['dataCodes'])+2)
 r=E.SubElement(body,q('row'),r='1',ht='30',customHeight='1');r.append(textcell('A1','Release year. Overall, goal and indicator scores are normalized to 0-100; missing values are n/a.',style(oldcells['A1'].get('s','0'),wrap=True)))
 r=E.SubElement(body,q('row'),r='2',ht='30',customHeight='1')
 for ci,code in enumerate(['unit code','year']+cfg['dataCodes'],1):r.append(textcell(col(ci)+'2',code,style(oldcells[('A' if ci==1 else 'B' if ci==2 else 'C')+'2'].get('s','0'),wrap=True)))
 idstyle=oldcells['A3'].get('s','0');scorestyle=style(oldcells['C3'].get('s','0'),general=True)
 # Build score rows as exact XML literals, avoiding a second million-node DOM.
 header_xml=E.tostring(body,encoding='unicode')
 header_xml=header_xml[header_xml.index('>')+1:header_xml.rindex('</')].replace('ns0:','')
 body_chunks=[f'<sheetData>{header_xml}']
 letters=[col(i) for i in range(3,len(cfg['dataCodes'])+3)]
 for rn,rec in enumerate(cfg['records'],3):
  cells=[f'<row r="{rn}" ht="15" customHeight="1"><c r="A{rn}" s="{idstyle}" t="inlineStr"><is><t>{rec["Country"]}</t></is></c><c r="B{rn}" s="{idstyle}" t="n"><v>{rec["Year"]}</v></c>']
  for letter,code in zip(letters,cfg['dataCodes']):
   v=rec['Values'][code]
   cells.append(f'<c r="{letter}{rn}" s="{scorestyle}" t="inlineStr"><is><t>n/a</t></is></c>' if v=='n/a' else f'<c r="{letter}{rn}" s="{scorestyle}" t="n"><v>{v}</v></c>')
  cells.append('</row>');body_chunks.append(''.join(cells))
 body_chunks.append('</sheetData>');body_xml=''.join(body_chunks).encode('utf-8');del body_chunks
 marker=E.Comment('SDG_DATA');data.replace(sd,marker);del sd;oldcells={}
 data.find(q('dimension')).set('ref',f'A1:{lastcol}{len(cfg["records"])+2}')
 cols=data.find(q('cols'))
 if cols is None:cols=E.Element(q('cols'));data.insert(list(data).index(marker),cols)
 else:cols.clear()
 for lo,hi,width in [(1,1,12),(2,2,8),(3,3,14),(4,20,14),(21,len(cfg['dataCodes'])+2,24)]:E.SubElement(cols,q('col'),min=str(lo),max=str(hi),width=str(width),customWidth='1')
 view=data.find(q('sheetViews')+'/'+q('sheetView'))
 for node in list(view):
  if E.QName(node).localname in ['pane','selection']:view.remove(node)
 view.insert(0,E.Element(q('pane'),xSplit='2',ySplit='2',topLeftCell='C3',activePane='bottomRight',state='frozen'));E.SubElement(view,q('selection'),pane='bottomRight',activeCell='C3',sqref='C3')
 merges=data.find(q('mergeCells'))
 if merges is not None:
  for m in list(merges):
   if m.get('ref').startswith('A1:'):m.set('ref',f'A1:{lastcol}1')
 filt=data.find(q('autoFilter'))
 if filt is not None:filt.set('ref',f'A2:{lastcol}{len(cfg["records"])+2}')
 replacements[bp['data']]=xml(data).replace(b'<!--SDG_DATA-->',body_xml)
 print('Score table packaged',flush=True)
 for name in ['levels','indice','Comments']:
  root=E.fromstring(b.read(bp[name]));sd=root.find(q('sheetData'));rows={int(r.get('r')):r for r in sd};orig={c.get('r'):c for row in sd for c in row}
  for row in authored(name).find(q('sheetData')):
   rn=int(row.get('r'))
   if rn not in rows:rows[rn]=E.SubElement(sd,q('row'),r=str(rn))
   for c in row:
    ref=c.get('r');old=orig.get(ref);c.set('s',old.get('s','0') if old is not None else orig.get('A2',next(iter(orig.values()))).get('s','0'))
    if name=='Comments' or ref=='R2':c.set('s',style(c.get('s'),wrap=True))
    if old is not None:rows[rn].replace(old,c)
    else:rows[rn].append(c)
  if name=='Comments':
   merges=root.find(q('mergeCells'))
   if merges is None:merges=E.Element(q('mergeCells'));root.insert(list(root).index(sd)+1,merges)
   for rn in range(4,8):E.SubElement(merges,q('mergeCell'),ref=f'A{rn}:S{rn}');rows[rn].set('ht','60');rows[rn].set('customHeight','1')
   merges.set('count',str(len(merges)));root.find(q('dimension')).set('ref','A1:S7')
  if name=='indice':rows[2].set('ht','200');rows[2].set('customHeight','1')
  for row in sd:
   cells=sorted(list(row),key=lambda c:(len(c.get('r').rstrip('0123456789')),c.get('r')))
   for c in list(row):row.remove(c)
   row.extend(cells)
  replacements[bp[name]]=xml(root)
 fills.set('count',str(len(fills)));xfs.set('count',str(len(xfs)));replacements['xl/styles.xml']=xml(styles)
 wb=E.fromstring(b.read('xl/workbook.xml'));calc=wb.find(q('calcPr'))
 if calc is None:calc=E.SubElement(wb,q('calcPr'))
 calc.attrib.update({'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1'})
 replacements['xl/workbook.xml']=xml(wb)
 with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
  for entry in b.infolist():z.writestr(entry,replacements.get(entry.filename,b.read(entry.filename)))
print(out)
