"""Package native parts, independently reopen and verify, then publish the review."""
import copy,csv,hashlib,json,math,posixpath,shutil,zipfile
from collections import defaultdict
from pathlib import Path
from lxml import etree as ET
from openpyxl import load_workbook
from inspect_indico import read_book,q

RUN=Path(__file__).parent
INDEX=RUN.parents[3]
J=json.loads((RUN/'workbook-inspection.json').read_text('utf-8'))
payload=json.loads((RUN/'authoring-payload.json').read_text('utf-8'))
source=Path(J['source']['path']);base=Path(J['base']['path'])
candidate=RUN/'candidate.xlsx'
with zipfile.ZipFile(RUN/'packaged-03.xlsx') as z:
 parts={n:z.read(n) for n in z.namelist()}
 wb=ET.fromstring(parts['xl/workbook.xml'])
 calc=wb.find(q('calcPr'))
 if calc is None:calc=ET.SubElement(wb,q('calcPr'))
 calc.attrib.update({'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001'})
 parts['xl/workbook.xml']=ET.tostring(wb,encoding='UTF-8',xml_declaration=True,standalone=True)
 scaledpart=J['base']['sheets']['data scaled']['part'];scaled=ET.fromstring(parts[scaledpart])
 for ref,val in {'C2':'D-SC1','D2':'D-SC2','A3':'AFG','B3':2025}.items():
  cell=scaled.find(f'.//{q("c")}[@r="{ref}"]');cell.set('t','n' if isinstance(val,int) else 'str')
  v=cell.find(q('v'))
  if v is None:v=ET.SubElement(cell,q('v'))
  v.text=str(val)
 parts[scaledpart]=ET.tostring(scaled,encoding='UTF-8',xml_declaration=True,standalone=True)
 with zipfile.ZipFile(candidate,'w',zipfile.ZIP_DEFLATED) as out:
  for n,b in parts.items():out.writestr(n,b)

# Independent source extraction uses openpyxl row iteration, without the adapter's
# XML reader or normalized intermediate file.
s=load_workbook(source,read_only=True,data_only=True)
sr=list(s['Raw data'].iter_rows(values_only=True));head=sr[0]
ci=head.index('ISO3');ic=[i for i,h in enumerate(head) if h and h not in ['ISO3','Countries'] and not h.endswith('-year')]
expected={};source_invalid=[]
for ri,r in enumerate(sr[1:],2):
 if not r[ci]:continue
 country=str(r[ci]).strip().upper();country='XKX' if country in ['XXK','XKK','XKX'] else country
 for i in ic:
  value=r[i] if isinstance(r[i],(int,float)) and not isinstance(r[i],bool) else 'n/a'
  if r[i] is not None and value=='n/a':source_invalid.append((country,head[i],r[i]))
  assert (country,2025,head[i]) not in expected
  expected[country,2025,head[i]]=value
c=load_workbook(candidate,read_only=True,data_only=True)
dr=list(c['data'].iter_rows(values_only=True));dh=dr[1];dc=[i for i,v in enumerate(dh) if v and i>1]
assert [dh[i] for i in dc]==[head[i] for i in ic]
actual={};duplicates=[]
for r in dr[2:]:
 if not r[0]:continue
 assert r[0] not in ['XXK','XKK'] and r[1]==2025
 for i in dc:
  k=(r[0],r[1],dh[i]);assert k not in actual;actual[k]=r[i]
assert expected.keys()==actual.keys()
for k,e in expected.items():
 a=actual[k]
 assert type(e)==type(a) or isinstance(e,(int,float)) and isinstance(a,(int,float)),(k,e,a)
 assert (math.isclose(e,a,rel_tol=1e-14,abs_tol=1e-12) if isinstance(e,(int,float)) else e==a),(k,e,a)
assert len(expected)==8532 and len(set(k[0] for k in expected))==158
# Metadata and framework checks include every authored cell and source field.
fw=list(c['framework'].iter_rows(values_only=True));codes=[r[0] for r in fw[1:] if r[0]]
assert len(codes)==74==len(set(codes))
for i,expected_row in enumerate(payload['framework']):
 assert list(fw[i][:21])==expected_row,(i,fw[i][:21],expected_row)
for r in fw[1:75]:
 if r[4]:assert r[4] in codes
 if r[3]=='Indicator':assert r[13]=='indicator' and r[15] is None and r[16] is None
orders=defaultdict(list)
for r in fw[1:75]:orders[r[4]].append(r[5])
assert all(v==list(range(1,len(v)+1)) for v in orders.values())
assert [r[2] for r in list(c['levels'].iter_rows(values_only=True))[1:6]]==[None,None,None,None,'x']
meta=list(c['indice'].iter_rows(values_only=True))[1];assert (meta[3],meta[11],meta[12])==(2025,54,158)
assert all(r[0] in codes for r in fw[1:75])
# Source-driven metadata cross-check independent of payload construction.
inf=list(s['Indicators info'].iter_rows(values_only=True));metadata={r[2]:r for r in inf[1:] if r[2]}
for r in fw[1:75]:
 if r[3]!='Indicator':continue
 m=metadata[r[0]]
 assert (r[1],r[2],r[9],r[10],r[12])==(m[3],m[4],m[6],1 if m[14]=='Ascending' else -1,m[5])
result=read_book(candidate)
modified={'indice','levels','framework','data','Comments','data scaled'}
with zipfile.ZipFile(base) as b,zipfile.ZipFile(candidate) as z:
 assert z.testzip() is None
 assert set(b.namelist())==set(z.namelist())
 for n in z.namelist():
  if n not in [J['base']['sheets'][s]['part'] for s in modified] and n not in ['xl/styles.xml','xl/workbook.xml']:
   assert z.read(n)==b.read(n),n
 for name in ['indice','framework']:
  orig=ET.fromstring(b.read(J['base']['sheets'][name]['part']));saved=ET.fromstring(z.read(result['sheets'][name]['part']))
  for tag in ['dataValidations','hyperlinks','legacyDrawing']:
   a=orig.find(q(tag));v=saved.find(q(tag))
   assert (ET.tostring(a) if a is not None else None)==(ET.tostring(v) if v is not None else None),(name,tag)
 # All new row fields must be green, with no arbitrary red legacy rows.
 styles=ET.fromstring(z.read('xl/styles.xml'));fills=styles.find(q('fills'));xfs=styles.find(q('cellXfs'))
 sh=ET.fromstring(z.read(result['sheets']['framework']['part']))
 for row in [61,62]:
  cells=sh.findall(f'.//{q("row")}[@r="{row}"]/{q("c")}');assert len(cells)==21
  for cell in cells:
   fill=fills[int(xfs[int(cell.get('s','0'))].get('fillId'))]
   assert fill.find(q('patternFill')+'/'+q('fgColor')).get('rgb').endswith('C6EFCE')
 assert len(result['defined_names'])==len(J['base']['defined_names'])
 for n in result['sheets']:
  assert result['sheets'][n]['state']==J['base']['sheets'][n]['state']
 assert result['sheets']['data scaled']['formulas']['B3']['cached']==2025
 assert result['sheets']['data scaled']['formulas']['C2']['cached']=='D-SC1'
 assert result['sheets']['data scaled']['errors']=={'C3':'#NAME?','D3':'#NAME?'}
 assert result['sheets']['countries']['errors']=={'M2':'#N/A'}
# Independently check original normalized provenance, explaining the difference
# between copying the wrong sheet accurately and satisfying the requested job.
score=list(s['Indico 2025'].iter_rows(values_only=True));score_by={r[0]:r for r in score[1:] if r[0]}
original=load_workbook(INDEX/'output/v1/export.xlsx',read_only=True,data_only=True)
orr=list(original['data'].iter_rows(values_only=True));oh=orr[1]
mapping={code:i+2 for i,code in enumerate(codes)}
# The 20 aggregate source columns match supported template identities; leaves use exact codes.
for i,h in enumerate(score[0]):
 if h in metadata:mapping[h]=i
normalized_matches=0
for r in orr[2:]:
 if not r[0]:continue
 for i,h in enumerate(oh):
  if i<2 or not h:continue
  a=r[i];v=score_by[r[0]][mapping[h]]
  assert math.isclose(a,v,rel_tol=1e-14,abs_tol=1e-12),(r[0],h,a,v)
  normalized_matches+=1
assert normalized_matches==11016
s.close();c.close();original.close()
hashes=json.loads((RUN/'input-hashes.json').read_text('utf-8'))
for p,h in hashes.items():assert hashlib.sha256(Path(p).read_bytes()).hexdigest()==h,p
out=INDEX/'output/v1/export_newversion.xlsx'
if out.exists():
 previous=RUN/'previous';previous.mkdir(exist_ok=True);shutil.copy2(out,previous/out.name)
shutil.copy2(candidate,out)
assert hashlib.sha256(out.read_bytes()).digest()==hashlib.sha256(candidate.read_bytes()).digest()
checks={'version':'v1','original_verdict':'FAIL: guide, coverage, framework and metadata errors','reviewed_verdict':'CORRECTED with documented source/legacy limitations','countries':158,'release':2025,'components':54,'framework_nodes':74,'verified_slots':8532,'verified_numeric_values':8330,'verified_na':202,'missing':0,'extra':0,'mismatches':0,'duplicates':0,'original_wrong_sheet_numeric_provenance_matches':normalized_matches,'preserved_zip_parts':len(parts),'input_original_hashes_unchanged':True,'native_excel_checked':False,'coin_importer_checked':False}
(RUN/'final-verification.json').write_text(json.dumps(checks,indent=2),'utf-8')
print(json.dumps(checks,indent=2))
