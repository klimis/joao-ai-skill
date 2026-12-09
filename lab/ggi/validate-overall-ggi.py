"""Independent complete validation of the combined GGI and indicator sources."""
import csv,hashlib,json,math,posixpath,zipfile,sys
from collections import defaultdict
from pathlib import Path
from lxml import etree as E
import openpyxl
p=Path(__file__).parent;t=p/'tests';rp=p/'conversion.report.json';report=json.loads(rp.read_text(encoding='utf-8'));out=p/report['output']
staged='--staged' in sys.argv
if staged:out=t/'overall-update.tmp'
for name,digest in report['input_sha256'].items():assert hashlib.sha256((p/name).read_bytes()).hexdigest()==digest,name
csvvalues={};sums=defaultdict(list)
for r in csv.DictReader((p/'indicator_data_small.csv').open(encoding='utf-8-sig',newline='')):
 k=(r['ISO'],int(r['Year']),r['Indicator']);assert k not in csvvalues;csvvalues[k]=float(r['Value']);sums[k[2]].append(float(r['Value']))
source=openpyxl.load_workbook(p/'GGIndex_data-overall-only.xlsx',read_only=True,data_only=True)
overall={(r[2],r[5],'GGI'):r[3] for r in list(source.active.values)[1:]}
assert len(overall)==2624
expected=csvvalues|overall
w=openpyxl.load_workbook(out,read_only=True,data_only=False)
before=openpyxl.load_workbook(t/'before-overall.xlsx',read_only=True,data_only=False)
assert w.sheetnames==before.sheetnames
it=w['data'].iter_rows(values_only=True);next(it);header=next(it)
oldit=before['data'].iter_rows(values_only=True);next(oldit);oldheader=next(oldit)
assert list(header[2:])==report['data_components']
assert len(header)==51 and header[:3]==('unit code','year','GGI')
assert set(oldheader)-set(header)==set(report['removed_all_na_columns'])
seen=set();keys=set();actuals=defaultdict(list);missing=0
for r in it:
 key=r[:2];assert key not in keys;keys.add(key)
 for code,val in zip(header[2:],r[2:]):
  k=(*key,code)
  if k not in expected:assert val=='n/a',(k,val);missing+=1;continue
  assert isinstance(val,(int,float)) and math.isclose(val,expected[k],rel_tol=2e-15,abs_tol=1e-14),(k,val,expected[k])
  seen.add(k);actuals[code].append(val)
assert seen==set(expected)
assert all(actuals[c] for c in header[2:]),'All-n/a column remains'
assert keys=={r[:2] for r in oldit}
for code,vals in sums.items():assert math.isclose(math.fsum(vals),math.fsum(actuals[code]),rel_tol=2e-15,abs_tol=1e-10)
assert math.isclose(math.fsum(overall.values()),math.fsum(actuals['GGI']),rel_tol=2e-15)
fw=list(w['framework'].iter_rows(min_row=1,max_row=70,max_col=24,values_only=True));oldfw=list(before['framework'].iter_rows(min_row=1,max_row=70,max_col=24,values_only=True))
assert fw[2:]==oldfw[2:] and fw[0]==oldfw[0]
assert all(a==b for i,(a,b) in enumerate(zip(fw[1],oldfw[1])) if i!=15)
assert str(fw[1][15])=='2025'
codes={r[0] for r in fw[1:]};assert len(codes)==69
for row in fw[1:]:assert not row[4] or row[4] in codes
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda s:'{'+S+'}'+s
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {s.get('name'):(lambda a:a.lstrip('/') if a.startswith('/') else posixpath.normpath('xl/'+a))(rel[s.get('{'+R+'}id')]) for s in E.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
with zipfile.ZipFile(out) as z,zipfile.ZipFile(t/'before-overall.xlsx') as b:
 paths=parts(z);changed={paths[n] for n in ['data','framework','indice','Comments']};preserved=0
 for n in b.namelist():
  if n not in changed:assert z.read(n)==b.read(n),n;preserved+=1
 styles=E.fromstring(z.read('xl/styles.xml'));fills=styles.find(q('fills'));xfs=styles.find(q('cellXfs'))
 root=E.fromstring(z.read(paths['framework']));r=root.find(q('sheetData')+'/'+q('row')+'[@r="2"]')
 for c in r:
  fill=fills[int(xfs[int(c.get('s','0'))].get('fillId'))];color=fill.find(q('patternFill')+'/'+q('fgColor'))
  assert color is None or color.get('rgb')!='FFFFC7CE','GGI is still highlighted missing'
 # Compact fixture for visual review; final workbook stays untouched.
 with zipfile.ZipFile(t/'overall-visual-check.xlsx','w',zipfile.ZIP_DEFLATED) as v:
  for entry in z.infolist():
   content=z.read(entry.filename)
   if entry.filename==paths['data']:
    doc=E.fromstring(content);sd=doc.find(q('sheetData'))
    for rr in list(sd):
     if int(rr.get('r'))>8:sd.remove(rr)
    doc.find(q('dimension')).set('ref','A1:AY8');content=E.tostring(doc,encoding='UTF-8',xml_declaration=True,standalone=True)
   v.writestr(entry,content)
report.update(validation='PASS',verified_numeric_values=len(seen),verified_missing_cells=missing,verified_country_year_rows=len(keys),preserved_workbook_parts_this_update=preserved,all_na_columns_remaining=0)
report['validated_file_sha256']=hashlib.sha256(out.read_bytes()).hexdigest()
report['validation_target']='staged update' if staged else report['output']
rp.write_text(json.dumps(report,indent=2),encoding='utf-8')
print(json.dumps({k:report[k] for k in ['validation','overall_values_added','verified_numeric_values','verified_missing_cells','all_na_columns_remaining','preserved_workbook_parts_this_update']}))
