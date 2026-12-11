from pathlib import Path
import json,collections,hashlib,zipfile,posixpath,shutil,sys,unicodedata
from lxml import etree as E
import openpyxl
RUN=Path(__file__).resolve().parent;p=json.loads((RUN/'plan.json').read_text(encoding='utf-8'));target=Path(p['output']);path=RUN/'prepared.xlsx' if '--publish' in sys.argv else target
w=openpyxl.load_workbook(path,data_only=False);cached=openpyxl.load_workbook(path,data_only=True);b=openpyxl.load_workbook(p['base'],data_only=False);original=openpyxl.load_workbook(p['original'],data_only=False);s=openpyxl.load_workbook(p['source'],data_only=False)
norm=lambda v:' '.join(unicodedata.normalize('NFKC',str(v)).casefold().split())
lookup={norm(r[6]):r[3] for r in b['countries'].iter_rows(min_row=2,values_only=True) if r[6]};lookup.update({norm(k):v for k,v in p['aliases'].items()})
mapping={'Overall Score':'IEF','Property Rights':'RUL_PR','Judicial Effectiveness':'RUL_JE','Government Integrity':'RUL_GI','Tax Burden':'GOV_TB','Government Spending':'GOV_GS','Fiscal Health':'GOV_FH','Business Freedom':'REG_BF','Labor Freedom':'REG_LF','Monetary Freedom':'REG_MF','Trade Freedom':'OPE_TF','Investment Freedom':'OPE_IF','Financial Freedom':'OPE_FF'}
expected={};sh=s['in'];heads=[c.value for c in sh[1]]
assert sh.max_row==185 and sh.max_column==15 and s.sheetnames==['in']
for row in sh.iter_rows(min_row=2,values_only=True):
 country=lookup[norm(row[0])];assert row[1]==2026
 for name,value in zip(heads[2:],row[2:]):
  code=mapping[name];key=(country,2026,code);assert key not in expected;expected[key]='n/a' if str(value).strip().lower()=='n/a' or value is None else value
actual={};rowkeys=[];headers=[w['data'].cell(2,c).value for c in range(3,20)];assert headers==p['aggregate_codes']
for row in w['data'].iter_rows(min_row=3,values_only=True):
 if row[0] is None:assert all(x is None for x in row);continue
 rowkeys.append((row[0],row[1]));assert all(v is None for v in row[19:])
 for code,v in zip(headers,row[2:19]):
  key=(row[0],row[1],code);assert key not in actual;actual[key]=v
assert len(rowkeys)==len(set(rowkeys))==184
assert set(c for c,y in rowkeys)==set(c for c,y,k in expected) and {y for c,y in rowkeys}=={2026}
for key,v in expected.items():assert actual[key]==v,(key,actual[key],v)
for key,v in actual.items():
 if key not in expected:assert key[2] in ['RUL','GOV','REG','OPE'] and v=='n/a'
assert len(actual)==3128 and sum(isinstance(v,(int,float)) for v in actual.values())==2352 and sum(v=='n/a' for v in actual.values())==776
assert sum(v for v in expected.values() if isinstance(v,(int,float)))==sum(v for k,v in actual.items() if isinstance(v,(int,float)))
fw={};orders=collections.defaultdict(list);new=set(p['new_codes'])
for ri,row in enumerate(w['framework'].iter_rows(min_row=2,values_only=True),2):
 if not row[0]:assert all(x is None for x in row);continue
 assert row[0] not in fw;fw[row[0]]=row;orders[row[4]].append(row[5]);assert row[3] in ['Index','Pillar','Component','Sub-factor']
 if row[3]!='Sub-factor':assert row[16]=='score' and row[18]==0 and row[19]==100
 else:assert row[23] in ['Raw data unavailable. See Comments.','Raw data/unit unresolved. See Comments.']
 colors={w['framework'].cell(ri,c).fill.fgColor.rgb for c in range(1,25)}
 if row[0] in new:assert colors=={'FFC6EFCE'},(row[0],colors)
 else:assert 'FFC6EFCE' not in colors and 'FFFFC7CE' not in colors and '00FFC7CE' not in colors
assert len(fw)==62 and [list(row[:24]) for row in fw.values()]==p['framework']
assert sum(r[3]=='Sub-factor' for r in fw.values())==45
for code in fw:
 seen=set();cur=code
 while cur:assert cur in fw and cur not in seen;seen.add(cur);cur=fw[cur][4]
for seq in orders.values():assert sorted(seq)==list(range(1,len(seq)+1))
assert set(headers).issubset(fw)
basecodes={r[0] for r in b['framework'].iter_rows(min_row=2,values_only=True) if r[0]};assert set(fw)-basecodes==new and basecodes-set(fw)==set()
for row in b['framework'].iter_rows(min_row=2,values_only=True):
 if row[0]:assert fw[row[0]][2]==row[2]
assert w['indice']['K2'].value==original['indice']['K2'].value==p['protected_description']
for sn,edits in p['edits'].items():
 for addr,value in edits.items():assert w[sn][addr].value==value
assert w['indice']['D2'].value==2026 and w['indice']['N2'].value=='Index'
for addr in ['G2','H2','I2']:assert w['indice'][addr].hyperlink.target==w['indice'][addr].value
assert [w['levels'].cell(r,3).value for r in range(2,6)]==['x','x','x',None]
assert w.defined_names['indicators'].attr_text=='framework!$A$2:$A$63' and w.defined_names['levels'].attr_text=='levels!$A$2:$A$5'
assert w['data'].freeze_panes=='C3'
assert [w['Comments'].cell(r,1).value for r in range(4,15)]==p['notes']
assert all(w['data scaled'][addr].value is None for addr in ['A3','B3','C3','D3'])
assert [w['countries'].cell(247,c).value for c in range(1,10)]==p['country_row']
assert cached['countries']['M2'].value in ['',None]
assert set(c for c,y in rowkeys if c in ['XXK','XKK','XKX'])=={'XKX'}
assert not any(c.value in ['XXK','XKK'] for row in w['countries'] for c in row)
# Verify saved formulas and caches, rather than accepting formula text alone.
formulas=[]
for sheet in w:
 for row in sheet:
  for c in row:
   if c.data_type=='f':
    assert '#ref!' not in c.value.casefold();formulas.append((sheet.title,c.coordinate,c.value,cached[sheet.title][c.coordinate].value))
assert len(formulas)==3,formulas
assert cached['data scaled']['C2'].value=='IEF' and cached['data scaled']['D2'].value=='RUL'
# Unrelated original typed content remains intact; restoration changes only its native packaging.
for sheet in original:
 if sheet.title in ['indice','levels','framework','data','data scaled','countries','Comments']:continue
 for row in sheet:
  for c in row:assert w[sheet.title][c.coordinate].value==c.value,(sheet.title,c.coordinate)
for row in original['indice']:
 for c in row:
  if c.coordinate not in p['edits']['indice']:assert c.value==w['indice'][c.coordinate].value
assert w.sheetnames==original.sheetnames==b.sheetnames
inputs=json.loads((RUN/'inputs.json').read_text(encoding='utf-8'))
for info in inputs.values():assert hashlib.sha256(Path(info['path']).read_bytes()).hexdigest()==info['sha256']
with zipfile.ZipFile(p['base']) as bz,zipfile.ZipFile(path) as z:
 assert set(z.namelist())==set(bz.namelist()) and z.testzip() is None
 for name in z.namelist():
  if any(k in name for k in ['comments','customXml','drawings']):assert z.read(name)==bz.read(name),name
  if name.endswith('.xml') or name.endswith('.rels'):E.fromstring(z.read(name))
  if name.endswith('.rels'):
   folder='' if name=='_rels/.rels' else posixpath.dirname(posixpath.dirname(name))
   for rel in E.fromstring(z.read(name)):
    if rel.get('TargetMode')!='External':
     targetpart=rel.get('Target').lstrip('/') if rel.get('Target').startswith('/') else posixpath.normpath('/'+folder+'/'+rel.get('Target')).lstrip('/');assert targetpart in z.namelist(),(name,targetpart)
 assert w.calculation.calcMode=='autoNoTable' and w.calculation.iterate and w.calculation.iterateCount==100 and w.calculation.iterateDelta==0.001
if '--publish' in sys.argv:
 if target.exists():
  previous=RUN/'previous';previous.mkdir(exist_ok=True);shutil.copy2(target,previous/target.name)
 shutil.copy2(path,target);saved=openpyxl.load_workbook(target,data_only=True);assert saved['indice']['K2'].value==p['protected_description'];assert saved['data']['S186'].value==w['data']['S186'].value
result={'original_verdict':'correction required','reviewed_verdict':'supplied observations corrected and verified; methodological coverage remains incomplete','original_comparison':p['comparison'],'reviewed_countries':184,'edition':2026,'source_numeric_verified':2352,'source_missing_markers_verified':40,'saved_aggregate_slots':3128,'unsupplied_pillar_slots':736,'framework_nodes':62,'sub_factor_definitions':45,'new_codes':p['new_codes'],'removed_codes':[],'unresolved_unit_codes':p['unresolved_unit_codes'],'indice_description_unchanged':True,'inputs_original_export_unchanged':True,'native_template_parts_restored':True,'formulas_and_caches':formulas,'native_excel_reopening':'not performed','guide':'input/user/guide.txt is empty'}
(RUN/'verification.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({k:v for k,v in result.items() if k not in ['original_comparison','unresolved_unit_codes','formulas_and_caches']},indent=2))
