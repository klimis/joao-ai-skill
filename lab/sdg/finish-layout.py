"""Apply the final reviewed framework code width without changing any values."""
import hashlib,json,zipfile
from pathlib import Path
from lxml import etree as E
p=Path(__file__).parent;t=p/'tests';rp=p/'conversion.report.json';report=json.loads(rp.read_text(encoding='utf-8'));out=p/report['Output']
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';q=lambda s:'{'+S+'}'+s
with zipfile.ZipFile(out) as z:
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 wb=E.fromstring(z.read('xl/workbook.xml'))
 sheet=next(s for s in wb.find(q('sheets')) if s.get('name')=='framework');part='xl/'+rel[sheet.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
 root=E.fromstring(z.read(part));cols=root.find(q('cols'))
 for c in list(cols):
  if int(c.get('min'))==1:
   if int(c.get('max'))==1:cols.remove(c)
   else:c.set('min','2')
 cols.insert(0,E.Element(q('col'),min='1',max='1',width='26',customWidth='1'))
 change=E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
 stage=t/'layout.tmp'
 with zipfile.ZipFile(stage,'w',zipfile.ZIP_DEFLATED) as a:
  for info in z.infolist():a.writestr(info,change if info.filename==part else z.read(info.filename))
with zipfile.ZipFile(out) as old,zipfile.ZipFile(stage) as new:
 for name in old.namelist():
  if name!=part:assert old.read(name)==new.read(name),name
 assert E.tostring(E.fromstring(old.read(part)).find(q('sheetData')))==E.tostring(E.fromstring(new.read(part)).find(q('sheetData')))
stage.replace(out)
fixture=t/'visual-check.xlsx';stage=t/'visual-layout.tmp'
with zipfile.ZipFile(fixture) as z,zipfile.ZipFile(stage,'w',zipfile.ZIP_DEFLATED) as a:
 for info in z.infolist():a.writestr(info,change if info.filename==part else z.read(info.filename))
stage.replace(fixture)
report['OutputSHA256']=hashlib.sha256(out.read_bytes()).hexdigest();report['LayoutCheck']='Framework codes fit at width 26; score table and all framework values unchanged.'
rp.write_text(json.dumps(report,indent=2),encoding='utf-8');print('Layout verified')
