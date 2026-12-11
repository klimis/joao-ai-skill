import json,zipfile,posixpath,re
from pathlib import Path
from lxml import etree as E
RUN=Path(__file__).resolve().parent;p=json.loads((RUN/'plan.json').read_text(encoding='utf-8'))
with zipfile.ZipFile(RUN/'native.xlsx') as z:parts={n:z.read(n) for n in z.namelist()}
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda t:'{'+N+'}'+t
book=E.fromstring(parts['xl/workbook.xml']);rels=E.fromstring(parts['xl/_rels/workbook.xml.rels']);ids={r.get('Id'):posixpath.normpath('/xl/'+r.get('Target')).lstrip('/') for r in rels};paths={x.get('name'):ids[x.get('{'+R+'}id')] for x in book.find(q('sheets'))}
for dn in book.find(q('definedNames')):
 if dn.get('name')=='indicators':dn.text='framework!$A$2:$A$57'
 if dn.get('name')=='levels':dn.text='levels!$A$2:$A$5'
calc=book.find(q('calcPr'))
if calc is None:calc=E.SubElement(book,q('calcPr'))
calc.attrib.update({'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1','forceFullCalc':'1'})
parts['xl/workbook.xml']=E.tostring(book,xml_declaration=True,encoding='UTF-8',standalone=True)
ip=paths['indice'];rp=posixpath.dirname(ip)+'/_rels/'+posixpath.basename(ip)+'.rels';ir=E.fromstring(parts[rp]);t=E.fromstring(parts[ip]);byid={r.get('Id'):r for r in ir}
hs=t.find(q('hyperlinks'))
if hs is None:
 hs=E.Element(q('hyperlinks'));ix=next((i for i,x in enumerate(t) if E.QName(x).localname in ['printOptions','pageMargins','pageSetup','headerFooter','drawing','legacyDrawing','extLst']),len(t));t.insert(ix,hs)
for addr in ['G2','H2','I2']:
 h=hs.find(f'{q("hyperlink")}[@ref="{addr}"]')
 if h is None:
  ident='rId'+str(1+max([int(re.search(r'\d+$',i).group()) for i in byid if re.search(r'\d+$',i)] or [0]))
  rel=E.SubElement(ir,'{http://schemas.openxmlformats.org/package/2006/relationships}Relationship',Id=ident,Type=R+'/hyperlink',TargetMode='External',Target=p['edits']['indice'][addr]);byid[ident]=rel
  h=E.SubElement(hs,q('hyperlink'),ref=addr);h.set('{'+R+'}id',ident)
 else:byid[h.get('{'+R+'}id')].set('Target',p['edits']['indice'][addr])
parts[ip]=E.tostring(t,xml_declaration=True,encoding='UTF-8',standalone=True)
parts[rp]=E.tostring(ir,xml_declaration=True,encoding='UTF-8',standalone=True)
if (RUN/'targeted-edits.json').exists():
 changes=json.loads((RUN/'targeted-edits.json').read_text(encoding='utf-8'))
 for sn,edits in changes.items():
  tree=E.fromstring(parts[paths[sn]])
  for addr,value in edits.items():
   cell=tree.find(f'.//{q("c")}[@r="{addr}"]');assert cell is not None
   for child in list(cell):
    if child.tag in [q('f'),q('v'),q('is')]:cell.remove(child)
   cell.attrib.pop('t',None)
   if value is not None:
    cell.set('t','inlineStr');E.SubElement(E.SubElement(cell,q('is')),q('t')).text=value
    row=cell.getparent();row.set('ht',str(max(float(row.get('ht','15')),18*((len(value)+84)//85)+12)));row.set('customHeight','1')
  parts[paths[sn]]=E.tostring(tree,xml_declaration=True,encoding='UTF-8',standalone=True)
with zipfile.ZipFile(RUN/'prepared.xlsx','w',zipfile.ZIP_DEFLATED) as z:
 for name,data in parts.items():z.writestr(name,data)
print('Prepared native package')
