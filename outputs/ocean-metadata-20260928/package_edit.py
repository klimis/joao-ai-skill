import pathlib,zipfile,json,copy,re,sys
from lxml import etree as E
from openpyxl.utils.cell import column_index_from_string as ci,get_column_letter as cl
import openpyxl
D=pathlib.Path(__file__).parent; P=pathlib.Path(r'C:\Users\klimi\Desktop\ocean')
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; ns={'m':N}
def tag(x):return '{'+N+'}'+x
def shift(ref):
 return re.sub(r'(\$?)([A-Z]+)(\$?\d+)',lambda m:m[1]+cl(ci(m[2])+(ci(m[2])>=5))+m[3],ref)
for i in range(2,5):
 name=f'Priority {i} - New.xlsx'
 with zipfile.ZipFile(P/name) as z:
  xml=E.fromstring(z.read('xl/worksheets/sheet1.xml'))
  if sys.argv[1]=='prepare':
   print(name,'metadata features',[e.tag.split('}')[-1] for e in xml], 'formulas',len(xml.findall('.//m:f',ns)))
   refs=[]
   for part in z.namelist():
    if part.endswith('.xml') and part.startswith('xl/worksheets/'):
     x=z.read(part)
     if b'Metadata!' in x or b"Metadata'!" in x:refs.append(part)
   print('references to Metadata',refs)
   with zipfile.ZipFile(D/f'meta{i}.zip','w',zipfile.ZIP_DEFLATED) as o:
    for part in z.namelist():
     if re.match(r'xl/worksheets/(?:_rels/)?sheet(?!1\.xml)\d+\.xml',part):continue
     data=z.read(part)
     if part=='xl/_rels/workbook.xml.rels':
      w=E.fromstring(data)
      for r in list(w):
       if r.get('Type','').endswith('/worksheet') and not r.get('Target','').endswith('/sheet1.xml'):w.remove(r)
      data=E.tostring(w,encoding='utf-8',xml_declaration=True)
     if part=='xl/workbook.xml':
      w=E.fromstring(data); sheets=w.find('m:sheets',ns)
      for s in list(sheets)[1:]:sheets.remove(s)
      dn=w.find('m:definedNames',ns)
      if dn is not None:w.remove(dn)
      data=E.tostring(w,encoding='utf-8',xml_declaration=True)
     o.writestr(part,data)
  else:
   staged=openpyxl.load_workbook(D/f'staged{i}.xlsx',read_only=True,data_only=True)['Metadata']
   matches=json.loads((D/'matches.json').read_text('utf8'))
   rows=xml.find('m:sheetData',ns)
   if i!=3:
    for elem in xml.iter():
     for attr in ['ref','sqref','activeCell','topLeftCell']:
      if attr in elem.attrib:elem.set(attr,shift(elem.get(attr)))
    for row in rows:
     for c in row:
      c.set('r',shift(c.get('r')))
     if 'spans' in row.attrib:
      a,b=map(int,row.get('spans').split(':'));row.set('spans',f'{a}:{b+1}')
    cols=xml.find('m:cols',ns)
    if cols is not None:
     for c in list(cols):
      lo,hi=int(c.get('min')),int(c.get('max'))
      if lo>=5:c.set('min',str(lo+1));c.set('max',str(hi+1))
      elif hi>=5:
       tail=copy.deepcopy(c);tail.set('min','6');tail.set('max',str(hi+1));cols.append(tail);c.set('max','4')
     c=E.SubElement(cols,tag('col'),{'min':'5','max':'5','width':'60','customWidth':'1'})
     cols[:]=sorted(cols,key=lambda x:int(x.get('min')))
   def setvalue(rownum,col,value):
    row=next(r for r in rows if int(r.get('r'))==rownum)
    ref=f'{col}{rownum}'; c=next((c for c in row if c.get('r')==ref),None)
    if c is None:
     base=next((c for c in row if c.get('r')==f'D{rownum}'),None)
     c=E.Element(tag('c'),{'r':ref})
     if base is not None and 's' in base.attrib:c.set('s',base.get('s'))
     row.append(c);row[:]=sorted(row,key=lambda x:ci(re.sub(r'\d','',x.get('r'))))
    for child in list(c):c.remove(child)
    c.set('t','inlineStr');t=E.SubElement(E.SubElement(c,tag('is')),tag('t'));t.set('{http://www.w3.org/XML/1998/namespace}space','preserve');t.text=value or ''
   if i!=3:setvalue(1,'E',staged['E1'].value)
   for m in matches:
    if m['file']==name:
     for col in ['C','D','E']:setvalue(m['row'],col,staged[f'{col}{m["row"]}'].value)
   with zipfile.ZipFile(D/name,'w',zipfile.ZIP_DEFLATED) as o:
    for part in z.infolist():o.writestr(part,E.tostring(xml,encoding='utf-8',xml_declaration=True) if part.filename=='xl/worksheets/sheet1.xml' else z.read(part.filename))
   print('Saved',name)
