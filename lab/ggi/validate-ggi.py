"""Independent CSV-to-saved-XLSX checks, including preservation and hierarchy."""
import csv,json,math,hashlib,zipfile,posixpath
from pathlib import Path
from collections import defaultdict
from lxml import etree as ET
import openpyxl
p=Path(__file__).parent
report=json.loads((p/'conversion.report.json').read_text(encoding='utf-8'))
base=p/next(n for n in report['input_sha256'] if n.endswith('.xlsx'))
out=base.with_stem(base.stem+'_newversion')
for name,digest in report['input_sha256'].items(): assert hashlib.sha256((p/name).read_bytes()).hexdigest()==digest
w=openpyxl.load_workbook(out,read_only=True,data_only=False)
orig=openpyxl.load_workbook(base,read_only=True,data_only=False)
assert w.sheetnames==orig.sheetnames
src={}
totals=defaultdict(list)
for r in csv.DictReader((p/'indicator_data_small.csv').open(encoding='utf-8-sig',newline='')):
 k=(r['ISO'],int(r['Year']),r['Indicator']); assert k not in src
 src[k]=float(r['Value']); totals[k[2]].append(src[k])
rows=w['data'].iter_rows(values_only=True);next(rows);hdr=next(rows)
assert hdr[:2]==('unit code','year') and len(hdr)==71
assert len(set(hdr[2:]))==69
keys=set();seen=set();count=missing=0; sums=defaultdict(list)
for row in rows:
 iso,yr=row[:2];assert (iso,yr) not in keys;keys.add((iso,yr))
 for code,val in zip(hdr[2:],row[2:]):
  k=(iso,yr,code)
  if k not in src: assert val=='n/a';missing+=1;continue
  assert isinstance(val,(int,float)) and math.isclose(val,src[k],rel_tol=2e-15,abs_tol=1e-14),(k,val,src[k])
  count+=1;seen.add(k);sums[code].append(val)
assert seen==set(src) and len(keys)==report['country_year_rows']
for c in totals: assert math.isclose(math.fsum(totals[c]),math.fsum(sums[c]),rel_tol=2e-15,abs_tol=1e-10)
fw=list(w['framework'].iter_rows(min_row=1,max_row=70,max_col=24,values_only=True))
mapping=json.loads((p/'mapping.json').read_text(encoding='utf-8'))
bycode={r[0]:r for r in fw[1:]};assert len(bycode)==69
for c in mapping['Components']: assert list(bycode[c['code']])==c['after'],(c['code'],[(i,a,b) for i,(a,b) in enumerate(zip(bycode[c['code']],c['after'])) if a!=b])
for code,r in bycode.items():
 seenparents=set();cursor=code
 while cursor:
  assert cursor in bycode and cursor not in seenparents
  seenparents.add(cursor);cursor=bycode[cursor][4]
ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {s.get('name'):(lambda t:t.lstrip('/') if t.startswith('/') else posixpath.normpath('xl/'+t))(rel[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]) for s in ET.fromstring(z.read('xl/workbook.xml')).find('s:sheets',ns)}
with zipfile.ZipFile(base) as b,zipfile.ZipFile(out) as z:
 bp=parts(b);op=parts(z)
 changed={bp[s] for s in ['framework','data','indice','Comments']}|{'xl/styles.xml','xl/workbook.xml'}
 preserved=[]
 for n in b.namelist():
  if n not in changed: assert b.read(n)==z.read(n),n;preserved.append(n)
 styles=ET.fromstring(z.read('xl/styles.xml'));fills=styles.find('s:fills',ns);xfs=styles.find('s:cellXfs',ns)
 f=ET.fromstring(z.read(op['framework']))
 for row in f.findall('s:sheetData/s:row',ns):
  if not 2 <= int(row.get('r')) <= 70: continue
  # Stable row order corresponds to original framework codes.
  code=fw[int(row.get('r'))-1][0]
  if code in report['missing_components']:
   for cell in row:
    xf=xfs[int(cell.get('s','0'))];fill=fills[int(xf.get('fillId'))]
    assert fill.find('s:patternFill/s:fgColor',ns).get('rgb').endswith('FFC7CE')
 d=ET.fromstring(z.read(op['data']))
 yellow=0
 for row in d.findall('s:sheetData/s:row',ns)[2:]:
  cell=row[0]; iso=''.join(cell.itertext())
  if iso in report['unknown_country_codes']:
   for cell in row:
    fill=fills[int(xfs[int(cell.get('s','0'))].get('fillId'))]
    assert fill.find('s:patternFill/s:fgColor',ns).get('rgb').endswith('FFEB9C')
   yellow+=1
 calc=ET.fromstring(z.read('xl/workbook.xml')).find('s:calcPr',ns)
 assert calc.get('calcMode')=='autoNoTable' and calc.get('iterate') in ['1','true']
report.update({'verified_numeric_values':count,'verified_missing_cells':missing,'verified_country_year_rows':len(keys),'preserved_workbook_parts':len(preserved),'yellow_country_rows':yellow,'validation':'PASS','output':out.name,'preexisting_issue':'data scaled contains invalid reference formulas, preserved unchanged','export_method':'Artifact Tool metadata authoring with native template XML preservation. Full data serialized as exact numeric CSV literals after full-size Artifact Tool export exceeded its 4 GB JS heap.','year_rule':'Preserve every observation year actually present (1961-2025). Metadata minYear/maxYear do not filter observations.','represented_metadata_components':'48 indicators, 16 Category pillars and four named dimensions; only GGI root absent from source files.'})
(p/'conversion.report.json').write_text(json.dumps(report,indent=2),encoding='utf-8')
print(json.dumps({k:report[k] for k in ['validation','verified_numeric_values','verified_missing_cells','verified_country_year_rows','preserved_workbook_parts','yellow_country_rows']}))
