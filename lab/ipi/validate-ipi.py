import pathlib,json,collections,hashlib,zipfile,warnings
import openpyxl
warnings.filterwarnings('ignore',category=UserWarning,module='openpyxl')
p=pathlib.Path(__file__).parent;m=json.loads((p/'mapping.json').read_text(encoding='utf-8-sig'))
src=openpyxl.load_workbook(p/m['SourceFile'],data_only=True)
out=p/(pathlib.Path(m['BaseFile']).stem+'_newversion.xlsx')
w=openpyxl.load_workbook(out,data_only=True)
expected={};input_cells=0
for plan in m['SheetEvidence']:
 sheet=src[plan['Sheet']]
 for r in list(sheet.values)[1:]:
  if not r[0]:continue
  iso='CIV' if r[1]=='CVI' else r[1]
  key=(iso,plan['Year']);assert key not in expected
  vals={}
  for col,code in plan['Columns'].items():
   v=r[openpyxl.utils.column_index_from_string(col)-1]
   if isinstance(v,str):v=float(v.replace(',','.')) if v.strip() else 'n/a'
   if v is None:v='n/a'
   vals[code]=v;input_cells+=1
  expected[key]=vals
sheet=w['data scores'];codes=[c.value for c in sheet[2]][2:]
assert codes==['IPI','C1','C2','C3','C4','C5','C6','C7','C8']
seen=set();checked=0;missing=0;counts=collections.Counter()
for r in list(sheet.values)[2:]:
 key=(r[0],r[1]);assert key not in seen;seen.add(key);counts[r[1]]+=1
 for code,v in zip(codes,r[2:]):
  assert v==expected[key].get(code,'n/a'),(key,code,v,expected[key].get(code))
  assert v=='n/a' or .999999<=v<=10.000001
  missing+=v=='n/a';checked+=1
assert seen==set(expected)
fw={r[0]:r for r in list(w['framework'].values)[1:] if r[0]};assert len(fw)==19
for code,row in fw.items():
 cur=code;ancestors=set()
 while cur:assert cur in fw and cur not in ancestors;ancestors.add(cur);cur=fw[cur][4]
for code in ('C7','C8'):
 row=next(row for row in w['framework'] if row[0].value==code)
 assert all(c.fill.fgColor.rgb=='FFC6EFCE' for c in row[:21])
 assert row[13].value=='score' and row[15].value==1 and row[16].value==10
for filename,h in m['InputHashes'].items():assert hashlib.sha256((p/filename).read_bytes()).hexdigest()==h
with zipfile.ZipFile(p/m['BaseFile']) as a,zipfile.ZipFile(out) as b:
 changed=[n for n in a.namelist() if a.read(n)!=b.read(n)]
 assert set(changed)=={'xl/worksheets/sheet6.xml','xl/worksheets/sheet7.xml','xl/styles.xml'}
 preserved=len(a.namelist())-len(changed)
audit={'status':'PASS','rows':len(seen),'countries':len({k[0] for k in seen}),'years':dict(sorted(counts.items())),'source_cells':input_cells,'exported_cells':checked,'missing_cells':missing,'framework_components':len(fw),'preserved_parts':preserved,'changed_parts':changed}
(p/'tests').mkdir(exist_ok=True)
(p/'tests'/'validation.json').write_text(json.dumps(audit,indent=2))
print(json.dumps(audit,indent=2))
