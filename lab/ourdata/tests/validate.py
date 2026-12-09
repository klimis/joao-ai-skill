from pathlib import Path
import openpyxl, json, hashlib
from zipfile import ZipFile
from lxml import etree as E
from decimal import Decimal

d=Path(__file__).resolve().parents[1]
m=json.loads((d/'mapping.json').read_text())
b=d/m['BaseFile']; s=d/m['SourceFile']; o=d/m['OutputFile']
source=openpyxl.load_workbook(s,data_only=True)
output=openpyxl.load_workbook(o,data_only=True)
base=openpyxl.load_workbook(b,data_only=True)
expected={r[0]:[r[4],r[1],r[2],r[3]] for r in source['Dati'].iter_rows(min_row=2,values_only=True) if r[0] and r[0]!='OECD'}
actual={r[0]:list(r[2:6]) for r in output['data'].iter_rows(min_row=3,max_row=43,values_only=True)}
assert expected==actual
assert len(actual)==41 and sum(len(v) for v in actual.values())==164
assert all(output['data'].cell(r,2).value==2025 for r in range(3,44))
assert 'OECD' not in actual
country_codes={r[3] for r in base['countries'].iter_rows(min_row=2,values_only=True) if r[3]}
assert set(actual)<=country_codes, set(actual)-country_codes
assert [output['data'].cell(2,c).value for c in range(3,7)]==['OURDATA','P1','P2','P3']
assert output['indice']['D2'].value==2026 and output['indice']['M2'].value==41
assert output['indice']['O2'].value=='Cecilia.Emilsson@oecd.org'
assert [(output['levels'].cell(r,1).value,output['levels'].cell(r,2).value,output['levels'].cell(r,3).value) for r in (2,3)]==[('Index',1,'x'),('Pillar',2,'x')]
fw=[list(r) for r in output['framework'].iter_rows(min_row=2,values_only=True) if r[0]]
assert len(fw)==4 and len({r[0] for r in fw})==4
assert fw[0][4] is None and all(r[4]=='OURDATA' and r[3]=='Pillar' for r in fw[1:])
assert [r[5] for r in fw[1:]]==[1,2,3]
assert all(r[16]=='score' and r[18]==0 and r[19]==1 and r[15]==2025 for r in fw)
assert all(output['framework'].cell(r,c).fill.fgColor.rgb=='FFC6EFCE' for r in range(2,6) for c in range(1,25))
assert sum(output['categories'].cell(r,3).value=='x' for r in range(1,46))==4
assert output.sheetnames.index('Comments')==output.sheetnames.index('breakdowns')+1
for row in output['Comments']:
 assert all(c.data_type!='n' for c in row if c.value is not None), 'No benchmark numbers may be retained'
for name in ['indice','developers','levels','framework','data','Comments']:
 assert not [(c.coordinate,c.value) for row in output[name] for c in row if c.data_type=='e'],name
ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
with ZipFile(s) as z:
 srcxml=E.fromstring(z.read('xl/worksheets/sheet1.xml'))
 srcvals={c.get('r'):c.find('s:v',ns).text for c in srcxml.findall('.//s:c',ns) if c.find('s:v',ns) is not None}
with ZipFile(o) as z:
 outxml=E.fromstring(z.read('xl/worksheets/sheet7.xml'))
 outvals={c.get('r'):c.find('s:v',ns).text for c in outxml.findall('.//s:c',ns) if c.find('s:v',ns) is not None}
 for rn,record in enumerate(m['Records'],3):
  for dst,src in zip('CDEF','EBCD'):
   assert srcvals[f'{src}{record["SourceRow"]}']==outvals[f'{dst}{rn}'], 'Raw precision changed'
with ZipFile(b) as bz,ZipFile(o) as oz:
 changed=set(m['ModifiedParts'])
 unchanged=[n for n in bz.namelist() if n not in changed]
 assert all(bz.read(n)==oz.read(n) for n in unchanged)
 assert set(oz.namelist())-set(bz.namelist())=={'xl/worksheets/sheet14.xml'}
for p in (b,s): assert hashlib.sha256(p.read_bytes()).hexdigest()==m['InputSHA256'][p.name]
result={'status':'PASS','edition':2026,'data_year':2025,'countries':41,'scores_checked':164,'raw_precision_checks':164,'framework_rows':4,'third_level_rows':0,'OECD_benchmark':'excluded entirely','zero_scores':sum(v==0 for row in actual.values() for v in row),'missing_scores':sum(v is None for row in actual.values() for v in row),'unmodified_parts_byte_identical':len(unchanged),'input_hashes_unchanged':True,'metadata_limitation':'Current comparable underlying-indicator count unverified; indice!L2 blank, explained in Comments.'}
(d/'validation-report.json').write_text(json.dumps(result,indent=2))
print(json.dumps(result))
