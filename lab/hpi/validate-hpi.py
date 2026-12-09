import pathlib,json,zipfile,hashlib,collections,warnings
import openpyxl
warnings.filterwarnings('ignore',category=UserWarning,module='openpyxl')
p=pathlib.Path(__file__).parent
report=json.loads((p/'conversion-report.json').read_text())
m=json.loads((p/'mapping.json').read_text())
s=openpyxl.load_workbook(p/m['SourceFile'],data_only=True)
b=openpyxl.load_workbook(p/m['BaseFile'],data_only=True)
o=openpyxl.load_workbook(p/report['Output'],data_only=True)
backend={(r[2],r[5]):r for r in list(s['All Data'].values)[2:]}
countries={r[2] for r in list(s['1. All countries'].values)[9:]}
assert len(countries)==155
assert [o['data'].cell(2,c).value for c in range(1,7)]==['unit code','year','HPI','LIF','LSAT','ECF']
seen=set();counts=collections.Counter();missing=collections.Counter();compared=0
for r in list(o['data'].values)[2:]:
 key=r[:2];assert key not in seen;seen.add(key)
 assert key[0] in countries and key[1] in range(2006,2026)
 source=backend.get(key)
 for code,col,v in zip(['HPI','LIF','LSAT','ECF'],[15,6,7,8],r[2:6]):
  expected=source[col] if source else None
  if expected in ('',None):assert v=='n/a';missing[code]+=1
  else:assert v==expected,(key,code,v,expected)
  compared+=1
 counts[key[1]]+=1
assert len(seen)==3100 and all(n==155 for n in counts.values())
fw={r[0]:r for r in list(o['framework'].values)[1:] if r[0]}
assert set(fw)=={'HPI','LIF','LAD','NCF','LSAT','ECF'}
for code,r in fw.items():
 cur=code;visited=set()
 while cur:assert cur not in visited;visited.add(cur);cur=fw[cur][4]
for row,color in [(4,'FFFFC7CE'),(5,'FFFFC7CE'),(6,'FFC6EFCE'),(7,'FFC6EFCE')]:
 assert all(o['framework'].cell(row,c).fill.fgColor.rgb==color for c in range(1,22))
yellow=0
for row in o['data'].iter_rows(min_row=3):
 if row[0].value=='XKX':assert all(c.fill.fgColor.rgb=='FFFFEB9C' for c in row[:6]);yellow+=1
assert yellow==20 and o['levels']['C3'].value=='x'
for filename,expected in report['InputsSHA256'].items():assert hashlib.sha256((p/filename).read_bytes()).hexdigest()==expected
with zipfile.ZipFile(p/m['BaseFile']) as z1,zipfile.ZipFile(p/report['Output']) as z2:
 assert set(z1.namelist())==set(z2.namelist())
 changed=[n for n in z1.namelist() if z1.read(n)!=z2.read(n)]
 assert set(changed)=={'xl/worksheets/sheet5.xml','xl/worksheets/sheet6.xml','xl/worksheets/sheet7.xml','xl/worksheets/sheet14.xml','xl/styles.xml'}
 preserved=len(z1.namelist())-len(changed)
overlap=diffs=0
for r in list(b['data'].values)[2:]:
 key=r[:2]
 if key not in seen:continue
 source=backend.get(key)
 if not source:continue
 for old,idx in [(r[2],15),(r[3],6)]:
  new=source[idx];overlap+=1
  if isinstance(old,(int,float)) and isinstance(new,(int,float)):diffs+=abs(old-new)>1e-12
  else:diffs+=old!=new
audit={'status':'PASS','verified_cells':compared,'missing_by_component':dict(missing),'years':dict(sorted(counts.items())),'kosovo_rows_yellow':yellow,'preserved_parts':preserved,'overlap_HPI_LIF_compared':overlap,'overlap_differences':diffs,'changed_parts':changed}
(p/'tests').mkdir(exist_ok=True)
(p/'tests'/'validation.json').write_text(json.dumps(audit,indent=2))
print(json.dumps(audit,indent=2))
