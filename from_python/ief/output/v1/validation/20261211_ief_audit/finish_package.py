from pathlib import Path
import json,zipfile,posixpath,re,sys
from lxml import etree as E
RUN=Path(__file__).resolve().parent;p=json.loads((RUN/'plan.json').read_text(encoding='utf-8'))
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda t:'{'+N+'}'+t
with zipfile.ZipFile(RUN/(sys.argv[1] if len(sys.argv)>1 else 'native.xlsx')) as z:parts={n:z.read(n) for n in z.namelist()}
book=E.fromstring(parts['xl/workbook.xml']);rels=E.fromstring(parts['xl/_rels/workbook.xml.rels']);ids={r.get('Id'):(r.get('Target').lstrip('/') if r.get('Target').startswith('/') else posixpath.normpath('xl/'+r.get('Target'))) for r in rels};paths={x.get('name'):ids[x.get('{'+R+'}id')] for x in book.find(q('sheets'))}
for dn in book.find(q('definedNames')):
 if dn.get('name')=='indicators':dn.text='framework!$A$2:$A$63'
 if dn.get('name')=='levels':dn.text='levels!$A$2:$A$5'
calc=book.find(q('calcPr'))
if calc is None:calc=E.SubElement(book,q('calcPr'))
calc.attrib.update({'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1','forceFullCalc':'1'})
parts['xl/workbook.xml']=E.tostring(book,xml_declaration=True,encoding='UTF-8',standalone=True)
ip=paths['indice'];rp=posixpath.dirname(ip)+'/_rels/'+posixpath.basename(ip)+'.rels';ir=E.fromstring(parts[rp]);t=E.fromstring(parts[ip]);byid={r.get('Id'):r for r in ir};hs=t.find(q('hyperlinks'))
for addr in ['G2','H2','I2']:
 h=hs.find(f'{q("hyperlink")}[@ref="{addr}"]')
 if h is None:
  ident='rId'+str(1+max([int(re.search(r'\d+$',i).group()) for i in byid if re.search(r'\d+$',i)] or [0]));rel=E.SubElement(ir,'{http://schemas.openxmlformats.org/package/2006/relationships}Relationship',Id=ident,Type=R+'/hyperlink',TargetMode='External',Target=p['edits']['indice'][addr]);byid[ident]=rel;h=E.SubElement(hs,q('hyperlink'),ref=addr);h.set('{'+R+'}id',ident)
 else:byid[h.get('{'+R+'}id')].set('Target',p['edits']['indice'][addr])
parts[ip]=E.tostring(t,xml_declaration=True,encoding='UTF-8',standalone=True);parts[rp]=E.tostring(ir,xml_declaration=True,encoding='UTF-8',standalone=True)
# Explicit null handling for unused inherited examples (Artifact import can retain a cleared formula).
sn=paths['data scaled'];tree=E.fromstring(parts[sn])
for addr in ['A3','B3','C3','D3']:
 cell=tree.find(f'.//{q("c")}[@r="{addr}"]')
 if cell is not None:
  for node in list(cell):
   if node.tag in [q('f'),q('v'),q('is')]:cell.remove(node)
  cell.attrib.pop('t',None)
parts[sn]=E.tostring(tree,xml_declaration=True,encoding='UTF-8',standalone=True)
with zipfile.ZipFile(RUN/'prepared.xlsx','w',zipfile.ZIP_DEFLATED) as z:
 for name,data in parts.items():z.writestr(name,data)
print('Prepared native-preserving IEF package')
