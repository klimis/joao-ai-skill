"""Reconcile every saved value with CSVs and all retained cells with snapshot."""
import csv,hashlib,json,math,posixpath,zipfile,sys
from collections import defaultdict
from pathlib import Path
from lxml import etree as E
import openpyxl
p=Path(__file__).parent;t=p/'tests';rp=p/'conversion.report.json';report=json.loads(rp.read_text(encoding='utf-8'));out=p/report['output']
staged='--staged' in sys.argv
if staged:out=t/'aggregate-update.tmp'
for name,digest in report['input_sha256'].items():
 if (p/name).exists():assert hashlib.sha256((p/name).read_bytes()).hexdigest()==digest,name
expected={};sums=defaultdict(list);source_missing=set();aggregate_numeric=0
for r in csv.DictReader((p/'indicator_data_small.csv').open(encoding='utf-8-sig',newline='')):
 k=(r['ISO'],int(r['Year']),r['Indicator']);assert k not in expected;v=float(r['Value']);expected[k]=v;sums[k[2]].append(v)
for r in csv.DictReader((p/'GGIndex_data_input.csv').open(encoding='utf-8-sig',newline='')):
 code='GGI' if r['Aggregation']=='Index' else r['Variable']
 k=(r['ISO'],int(r['Year']),code);assert k not in expected and k not in source_missing
 if r['Value'].strip().lower() in ['','n/a','na','null','nan']:source_missing.add(k);continue
 v=float(r['Value']);expected[k]=v;sums[code].append(v)
 if r['Aggregation'] in ['Category','Dimension']:aggregate_numeric+=1
w=openpyxl.load_workbook(out,read_only=True,data_only=False)
before=openpyxl.load_workbook(t/'before-aggregates.xlsx',read_only=True,data_only=False)
assert w.sheetnames==before.sheetnames
it=w['data'].iter_rows(values_only=True);next(it);header=next(it)
bit=before['data'].iter_rows(values_only=True);next(bit);oldheader=next(bit)
assert len(header)==71 and list(header[2:])==report['data_components']
assert set(header)-set(oldheader)==set(report['aggregate_components_added'])
oldidx={code:i for i,code in enumerate(oldheader)};idx={code:i for i,code in enumerate(header)}
seen=set();keys=set();actuals=defaultdict(list);missing=0;retained=0;rows=0
for r in it:
 old=next(bit);assert r[:2]==old[:2]
 for code,i in oldidx.items():assert r[idx[code]]==old[i],(r[:2],code,r[idx[code]],old[i]);retained+=1
 key=r[:2];assert key not in keys;keys.add(key);rows+=1
 for code,val in zip(header[2:],r[2:]):
  k=(*key,code)
  if k not in expected:assert val=='n/a',(k,val);missing+=1;continue
  assert isinstance(val,(int,float)) and math.isclose(val,expected[k],rel_tol=2e-15,abs_tol=1e-14),(k,val,expected[k])
  seen.add(k);actuals[code].append(val)
assert next(bit,None) is None and seen==set(expected)
assert {k[:2] for k in source_missing}<=keys
assert aggregate_numeric==61032 and len(source_missing)==17688
assert all(actuals[code] for code in header[2:]),'All-n/a column remains'
for code,vals in sums.items():assert math.isclose(math.fsum(vals),math.fsum(actuals[code]),rel_tol=2e-15,abs_tol=1e-10)
assert rows==report['country_year_rows']
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda s:'{'+S+'}'+s
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {s.get('name'):(lambda a:a.lstrip('/') if a.startswith('/') else posixpath.normpath('xl/'+a))(rel[s.get('{'+R+'}id')]) for s in E.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
with zipfile.ZipFile(out) as z,zipfile.ZipFile(t/'before-aggregates.xlsx') as b:
 paths=parts(z);changed={paths[n] for n in ['data','indice','Comments']};preserved=0
 for n in b.namelist():
  if n not in changed:assert z.read(n)==b.read(n),n;preserved+=1
 # All framework XML is unchanged, so prior code uniqueness/hierarchy/style
 # validation remains applicable. Inspect the new data area on a compact fixture.
 with zipfile.ZipFile(t/'aggregate-visual-check.xlsx','w',zipfile.ZIP_DEFLATED) as v:
  for entry in z.infolist():
   content=z.read(entry.filename)
   if entry.filename==paths['data']:
    doc=E.fromstring(content);sd=doc.find(q('sheetData'))
    for rr in list(sd):
     if int(rr.get('r'))>8:sd.remove(rr)
    doc.find(q('dimension')).set('ref','A1:BS8');content=E.tostring(doc,encoding='UTF-8',xml_declaration=True,standalone=True)
   v.writestr(entry,content)
report.update(validation='PASS',verified_numeric_values=len(seen),verified_missing_cells=missing,verified_country_year_rows=len(keys),preserved_workbook_parts_this_update=preserved,all_na_columns_remaining=0,verified_unchanged_previous_cells=retained,validated_file_sha256=hashlib.sha256(out.read_bytes()).hexdigest(),validation_target='staged update' if staged else report['output'])
rp.write_text(json.dumps(report,indent=2),encoding='utf-8')
print(json.dumps({k:report[k] for k in ['validation','aggregate_numeric_values_added','verified_numeric_values','verified_missing_cells','all_na_columns_remaining','preserved_workbook_parts_this_update','verified_unchanged_previous_cells']}))
