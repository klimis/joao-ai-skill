"""Finalize current reviewed absence rules, calculation mode and visual fixture."""
import json,zipfile,posixpath,copy
from pathlib import Path
from lxml import etree as E
p=Path(__file__).parent;cfg=json.loads((p/'tests/prepared.json').read_text(encoding='utf-8'));base=p/cfg['base'];out=base.with_stem(base.stem+'_newversion')
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda s:'{'+S+'}'+s
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {s.get('name'):(lambda t:t.lstrip('/') if t.startswith('/') else posixpath.normpath('xl/'+t))(rel[s.get('{'+R+'}id')]) for s in E.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
def xml(n):return E.tostring(n,encoding='UTF-8',xml_declaration=True,standalone=True)
with zipfile.ZipFile(base) as b,zipfile.ZipFile(out) as z:
 bp=parts(b);op=parts(z);replace={}
 fw=E.fromstring(z.read(op['framework']));orig=E.fromstring(b.read(bp['framework']))
 styles=E.fromstring(z.read('xl/styles.xml'));xfs=styles.find(q('cellXfs'));wrapped={}
 origcells={c.get('r'):c for c in orig.findall('.//'+q('c'))}
 for row in fw.find(q('sheetData')):
  rn=int(row.get('r'))
  if 2<=rn<=22 and cfg['framework'][rn-1][0] not in cfg['missing']:
   for c in row:
    old=origcells.get(c.get('r'));c.set('s',old.get('s','0'))
  if 23<=rn<=70:
   row.set('ht','60');row.set('customHeight','1')
   for c in row:
    col=''.join(filter(str.isalpha,c.get('r')))
    if col not in ['B','C','N','O']:continue
    old=c.get('s','0')
    if old not in wrapped:
     xf=copy.deepcopy(xfs[int(old)]);al=xf.find(q('alignment'))
     if al is None:al=E.SubElement(xf,q('alignment'))
     al.set('wrapText','1');al.set('vertical','center');xf.set('applyAlignment','1');xfs.append(xf);wrapped[old]=str(len(xfs)-1)
    c.set('s',wrapped[old])
 xfs.set('count',str(len(xfs)));replace['xl/styles.xml']=xml(styles)
 replace[op['framework']]=xml(fw)
 cm=E.fromstring(z.read(op['Comments']))
 for i,note in enumerate(cfg['comments'],4):
  c=cm.find('.//'+q('c')+f'[@r="A{i}"]')
  for ch in list(c):c.remove(ch)
  c.set('t','inlineStr');E.SubElement(E.SubElement(c,q('is')),q('t')).text=note[0]
 replace[op['Comments']]=xml(cm)
 wb=E.fromstring(z.read('xl/workbook.xml'));calc=wb.find(q('calcPr'))
 if calc is None:calc=E.SubElement(wb,q('calcPr'))
 calc.attrib.update({'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1'})
 replace['xl/workbook.xml']=xml(wb)
 tmp=p/'tests/finalized.tmp'
 with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as t:
  for entry in z.infolist():t.writestr(entry,replace.get(entry.filename,z.read(entry.filename)))
tmp.replace(out)
# This fixture crops only data rows to keep visual inspection within engine memory.
with zipfile.ZipFile(out) as z,zipfile.ZipFile(p/'tests/visual-check.xlsx','w',zipfile.ZIP_DEFLATED) as v:
 op=parts(z)
 for entry in z.infolist():
  content=z.read(entry.filename)
  if entry.filename==op['data']:
   doc=E.fromstring(content);sd=doc.find(q('sheetData'))
   for row in list(sd):
    if int(row.get('r'))>8:sd.remove(row)
   doc.find(q('dimension')).set('ref','A1:BS8');content=xml(doc)
  v.writestr(entry,content)
print('Finalized and prepared visual check')
