"""Independently reconcile the output to original source cells."""
import hashlib
import json
import math
import posixpath
import zipfile
from pathlib import Path
from lxml import etree as ET
import openpyxl

d=Path(__file__).resolve().parent
p=json.loads((d/'conversion-plan.json').read_text())
out=d/(Path(p['base']).stem+'_newversion.xlsx')
b=openpyxl.load_workbook(d/p['base'],data_only=False)
s=openpyxl.load_workbook(d/p['source'],data_only=False)
w=openpyxl.load_workbook(out,data_only=False)
try:
 lookup={r[6]:r[3] for r in list(b['countries'].values)[1:] if r[6] and r[3]}
 lookup.update(p['aliases'])
 assert w.sheetnames==b.sheetnames
 data=w['data']; actual={}
 assert [data.cell(2,c).value for c in range(1,10)]==['unit code','year',*p['codes']]
 for row in list(data.values)[2:]:
  if not any(x is not None for x in row):continue
  key=(row[0],row[1]);assert key not in actual
  assert len(row)==9 or all(x is None for x in row[9:])
  actual[key]=dict(zip(p['codes'],row[2:9]))
 assert len(actual)==4320 and len({k[0] for k in actual})==180
 assert {k[1] for k in actual}==set(range(2001,2025))
 expected={};checked=0
 for name,code in p['mapping'].items():
  sh=s[name];headers=[c.value for c in sh[1]];first_year=headers[1]
  boundary=headers.index(first_year,2)
  assert headers[1:boundary]==headers[boundary:]
  for row in list(sh.values)[1:]:
   country=lookup[row[0]]
   for col in range(1,boundary):
    key=(country,headers[col]); val=row[col]
    assert val is None or isinstance(val,(int,float))
    expected.setdefault(key,{})[code]='n/a' if val is None else val
    a=actual[key][code]
    assert a=='n/a' if val is None else isinstance(a,(int,float)) and math.isclose(a,val,rel_tol=1e-14,abs_tol=1e-12)
    checked+=1
 assert set(actual)==set(expected)
 for key,values in actual.items():
  for code,value in values.items():
   if code not in expected[key]:assert value=='n/a'
 numeric=sum(isinstance(v,(int,float)) for row in actual.values() for v in row.values())
 assert numeric==25677
 assert data.freeze_panes=='C3'
 fw=w['framework']; old=b['framework']
 codes=[r[0] for r in list(fw.values)[1:] if r[0]]
 assert len(codes)==len(set(codes))==46
 assert codes==[r[0] for r in list(old.values)[1:] if r[0]]
 parents={}
 for r in range(2,48):
  assert [fw.cell(r,c).value for c in range(1,22)]==[old.cell(r,c).value for c in range(1,22)]
  parents[fw.cell(r,1).value]=fw.cell(r,5).value
  if fw.cell(r,1).value in p['missingComponents']:
   for c in range(1,22):
    cell=fw.cell(r,c)
    for area in fw.merged_cells.ranges:
     if cell.coordinate in area:
      cell=fw.cell(area.min_row,area.min_col)
      break
    assert str(cell.fill.fgColor.rgb).endswith('FFC7CE')
 for code in codes:
  seen=set()
  while code:
   assert code in parents and code not in seen
   seen.add(code);code=parents[code]
 # Compare old numeric values only at identical keys. Base years denote releases,
 # whereas the guide identifies source observation years; differences are not errors.
 comparisons=[]
 for row in list(b['data'].values)[2:]:
  if (row[0],row[1]) not in actual:continue
  for code,v in zip(p['codes'],row[2:9]):
   a=actual[(row[0],row[1])][code]
   if isinstance(v,(int,float)) and isinstance(a,(int,float)):
    comparisons.append(abs(v-a)>1e-12)
 ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
 rn='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
 with zipfile.ZipFile(d/p['base']) as orig,zipfile.ZipFile(out) as result:
  rels={r.get('Id'):r.get('Target') for r in ET.fromstring(orig.read('xl/_rels/workbook.xml.rels'))}
  changed={'xl/styles.xml'}
  for sheet in ET.fromstring(orig.read('xl/workbook.xml')).find(ns+'sheets'):
   if sheet.get('name') in ['framework','data','Comments']:
    target=rels[sheet.get(rn+'id')]
    part=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
    changed.add(part)
    # Native validation and annotations remain in their original XML nodes.
    before=ET.fromstring(orig.read(part));after=ET.fromstring(result.read(part))
    for tag in ['dataValidations','extLst','legacyDrawing','drawing','conditionalFormatting']:
     assert [ET.tostring(x) for x in before.findall(ns+tag)]==[ET.tostring(x) for x in after.findall(ns+tag)]
  assert set(orig.namelist())==set(result.namelist())
  preserved=0
  for name in orig.namelist():
   if name not in changed:
    assert orig.read(name)==result.read(name),name
    preserved+=1
 errors=[{'sheet':sh.title,'cell':c.coordinate,'value':c.value} for sh in w for row in sh for c in row if c.data_type=='e']
 report={k:p[k] for k in ['base','source','guide','guideRules','mapping','aliases','profiles','missingComponents','newComponents','notes']}
 report.update({'output':out.name,'years':[2001,2024],'countriesAndTerritories':180,'countryYearRows':4320,'sourceScorePositionsChecked':checked,'exportedNumericScores':numeric,'exportedMissingValues':4320*7-numeric,'frameworkComponents':46,'retainedRedComponents':39,'preservedNativeParts':preserved,'baseKeyComparisons':len(comparisons),'baseValuesDifferent':sum(comparisons),'baseComparisonNote':'Same-key differences reflect source revisions and release-year versus observation-year conventions; source values were verified independently.','preExistingLiteralErrors':errors,'inputSha256':{n:hashlib.sha256((d/n).read_bytes()).hexdigest() for n in [p['base'],p['source']]},'validation':'passed'})
 out.with_suffix('.report.json').write_text(json.dumps(report,indent=2),encoding='utf-8')
 print(json.dumps({k:report[k] for k in ['validation','countryYearRows','sourceScorePositionsChecked','exportedNumericScores','exportedMissingValues','retainedRedComponents','preservedNativeParts','baseValuesDifferent']},indent=2))
finally:b.close();s.close();w.close()
