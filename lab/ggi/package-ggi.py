"""Insert Artifact Tool-authored values into the original native template parts.

Preserves all unrelated XML verbatim. Applies only conversion highlights, data
row extensions, numeric General display, and readable conversion notes.
"""
import copy,json,posixpath,zipfile,csv
from pathlib import Path
from lxml import etree as E
p=Path(__file__).parent
cfg=json.loads((p/'tests/prepared.json').read_text(encoding='utf-8'))
base=p/cfg['base'];out=base.with_stem(base.stem+'_newversion')
assert not out.exists()
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
q=lambda s:'{'+S+'}'+s
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {s.get('name'):(lambda t:t.lstrip('/') if t.startswith('/') else posixpath.normpath('xl/'+t))(rel[s.get('{'+R+'}id')]) for s in E.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
def xml(n):return E.tostring(n,encoding='UTF-8',xml_declaration=True,standalone=True)
with zipfile.ZipFile(base) as b,zipfile.ZipFile(p/'tests/authored.xlsx') as a:
 bp,ap=parts(b),parts(a)
 shared=E.fromstring(a.read('xl/sharedStrings.xml')) if 'xl/sharedStrings.xml' in a.namelist() else []
 styles=E.fromstring(b.read('xl/styles.xml'));fills=styles.find(q('fills'));xfs=styles.find(q('cellXfs'));cache={}
 def style(old,fill=None,wrap=None,general=False):
  key=(old,fill,wrap,general)
  if key in cache:return cache[key]
  xf=copy.deepcopy(xfs[int(old)])
  if fill:
   fid=next((i for i,f in enumerate(fills) if (f.find(q('patternFill')+'/'+q('fgColor')) is not None and f.find(q('patternFill')+'/'+q('fgColor')).get('rgb')==fill)),None)
   if fid is None:
    f=E.SubElement(fills,q('fill'));pat=E.SubElement(f,q('patternFill'),patternType='solid');E.SubElement(pat,q('fgColor'),rgb=fill);E.SubElement(pat,q('bgColor'),indexed='64');fid=len(fills)-1
   xf.set('fillId',str(fid));xf.set('applyFill','1')
  if wrap is not None:
   al=xf.find(q('alignment'))
   if al is None:al=E.SubElement(xf,q('alignment'))
   al.set('wrapText','1' if wrap else '0');al.set('vertical','center');xf.set('applyAlignment','1')
  if general:xf.set('numFmtId','0');xf.set('applyNumberFormat','1')
  xfs.append(xf);cache[key]=str(len(xfs)-1);return cache[key]
 def authored(name):
  root=E.fromstring(a.read(ap[name]))
  for cell in root.findall('.//'+q('c')):
   if cell.get('t')=='s':
    si=shared[int(cell.find(q('v')).text)];cell.remove(cell.find(q('v')));cell.set('t','inlineStr');inline=E.SubElement(cell,q('is'))
    for ch in si:inline.append(copy.deepcopy(ch))
  return root
 replacements={}
 for name in ['framework','data','indice','Comments']:
  root=E.fromstring(b.read(bp[name]));incoming=authored(name)
  sd=root.find(q('sheetData'));ins=incoming.find(q('sheetData'))
  origrows={int(r.get('r')):r for r in sd}
  origcells={c.get('r'):c for r in sd for c in r}
  if name=='data':
   # Native XML fallback after full-size Artifact Tool XLSX export exhausted
   # its 4 GB heap. Keep CSV numeric literals verbatim, without JS rounding.
   exact={(r['ISO'],int(r['Year']),r['Indicator']):r['Value'] for r in csv.DictReader((p/'indicator_data_small.csv').open(encoding='utf-8-sig',newline=''))}
   ins=E.Element(q('sheetData'))
   def colname(n):
    s=''
    while n:n,r=divmod(n-1,26);s=chr(65+r)+s
    return s
   letters=[colname(i) for i in range(1,72)]
   for rn,vals in enumerate(cfg['data'],1):
    row=E.SubElement(ins,q('row'),r=str(rn))
    for ci,v in enumerate(vals):
     if v is None:continue
     cell=E.SubElement(row,q('c'),r=letters[ci]+str(rn))
     if isinstance(v,(int,float)):
      cell.set('t','n');raw=str(v)
      if rn>2 and ci>1:raw=exact[(vals[0],vals[1],cfg['data'][1][ci])]
      E.SubElement(cell,q('v')).text=raw
     else:
      cell.set('t','inlineStr');E.SubElement(E.SubElement(cell,q('is')),q('t')).text=v
   sample=origrows[3];colstyles={''.join(filter(str.isalpha,c.get('r'))):c.get('s','0') for c in sample}
   for row in ins:
    rn=int(row.get('r'))
    if rn<=2:
     row.attrib.update(origrows[rn].attrib)
     for c in row:c.set('s',origcells.get(c.get('r'),sample[2]).get('s','0'))
    else:
     row.set('ht',sample.get('ht','15'));row.set('customHeight','1')
     iso=cfg['data'][rn-1][0]
     for c in row:
      col=''.join(filter(str.isalpha,c.get('r')));old=colstyles.get(col,sample[2].get('s','0'))
      c.set('s',style(old,fill='FFFFEB9C' if iso in cfg['unknown'] else None,general=col not in ['A','B']))
   root.replace(sd,ins);root.find(q('dimension')).set('ref',f'A1:BS{len(cfg["data"])}')
   view=root.find(q('sheetViews')+'/'+q('sheetView'))
   for ch in list(view):
    if E.QName(ch).localname in ['pane','selection']:view.remove(ch)
   view.insert(0,E.Element(q('pane'),xSplit='2',ySplit='2',topLeftCell='C3',activePane='bottomRight',state='frozen'))
   E.SubElement(view,q('selection'),pane='bottomRight',activeCell='C3',sqref='C3')
  else:
   edits={c.get('r'):c for r in ins for c in r}
   if name=='framework':
    columns={'B','C','K','L','N','O','P','Q','R','S','T','X'}
    for i,fr in enumerate(cfg['framework'][1:],2):
     row=origrows[i]
     if fr[0] in cfg['missing']:
      for c in row:c.set('s',style(c.get('s','0'),fill='FFFFC7CE'))
     else:
      for col in columns:
       ref=f'{col}{i}';old=origcells.get(ref)
       if old is not None:row.remove(old)
       if ref in edits:
        new=copy.deepcopy(edits[ref]);new.set('s',old.get('s','0') if old is not None else '0');row.append(new)
      children=sorted(list(row),key=lambda c:(len(''.join(filter(str.isalpha,c.get('r')))),c.get('r')))
      for c in list(row):row.remove(c)
      row.extend(children)
   elif name=='indice':
    old=origcells['R2'];new=copy.deepcopy(edits['R2']);new.set('s',style(old.get('s','0'),wrap=True));old.getparent().replace(old,new)
    origrows[2].set('ht','180');origrows[2].set('customHeight','1')
   else:
    for r in ins:
     rn=int(r.get('r'));r.set('ht','50');r.set('customHeight','1')
     for c in r:c.set('s',style(origcells['A2'].get('s','0'),wrap=True))
     if rn in origrows:sd.replace(origrows[rn],r)
     else:sd.append(r)
    merges=root.find(q('mergeCells'))
    if merges is None:
     merges=E.Element(q('mergeCells'));root.insert(list(root).index(sd)+1,merges)
    for i in range(4,9):E.SubElement(merges,q('mergeCell'),ref=f'A{i}:S{i}')
    merges.set('count',str(len(merges)))
   root.find(q('dimension')).set('ref','A1:S8' if name=='Comments' else root.find(q('dimension')).get('ref'))
  replacements[bp[name]]=xml(root)
 fills.set('count',str(len(fills)));xfs.set('count',str(len(xfs)));replacements['xl/styles.xml']=xml(styles)
 with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
  for entry in b.infolist():z.writestr(entry,replacements.get(entry.filename,b.read(entry.filename)))
print(out)
