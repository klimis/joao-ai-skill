"""Independent typed source-to-saved-XLSX reconciliation for the SDG conversion."""
import hashlib,json,math,posixpath,re,zipfile
from collections import defaultdict
from pathlib import Path
from lxml import etree as E
import openpyxl
p=Path(__file__).parent;t=p/'tests';rp=p/'conversion.report.json';report=json.loads(rp.read_text(encoding='utf-8'));cfg=json.loads((t/'prepared.json').read_text(encoding='utf-8'));mapping=json.loads((p/'mapping.json').read_text(encoding='utf-8'))
base=p/report['Base'];src=p/report['Source'];out=base.with_stem(base.stem+'_newversion')
for name,digest in report['InputHashes'].items():assert hashlib.sha256((p/name).read_bytes()).hexdigest()==digest,name
s=openpyxl.load_workbook(src,read_only=True,data_only=True);b=openpyxl.load_workbook(base,read_only=True,data_only=True);w=openpyxl.load_workbook(out,read_only=True,data_only=False)
assert w.sheetnames==b.sheetnames
alias=mapping['Alias'];target=lambda code:alias.get(code,code)
expected={};expected_sums=defaultdict(list);counts=defaultdict(int)
for name in ['SDR2026 Data','Backdated SDG Index']:
 it=s[name].values;h=next(it)
 if name=='SDR2026 Data':
  plan={'SDG':h.index('2026 SDG Index Score')}|{f'goal{i}':h.index(f'Goal {i} Score') for i in range(1,18)}|{target(c.split(': ',1)[1]):i for i,c in enumerate(h) if isinstance(c,str) and c.startswith('Normalized Score: ')}
 else:plan={'SDG':h.index('sdgi_s')}|{f'goal{i}':h.index(f'goal{i}') for i in range(1,18)}|{target(c[2:]):i for i,c in enumerate(h) if isinstance(c,str) and c.startswith('n_sdg')}
 assert set(plan)==set(cfg['dataCodes'])
 for row in it:
  iso=row[0]
  if not isinstance(iso,str) or not re.fullmatch('[A-Z]{3}',iso):continue
  year=2026 if name=='SDR2026 Data' else row[h.index('year')]
  key=(iso,year);assert key not in expected
  vals={}
  for code,ci in plan.items():
   v=row[ci]
   if v is None or (isinstance(v,str) and v.strip().lower() in ['', 'n/a','na','nan','..','null']):v='n/a'
   else:assert isinstance(v,(int,float)) and math.isfinite(v),(name,iso,year,code,v);expected_sums[code].append(v)
   vals[code]=v
  expected[key]=vals;counts[name]+=1
it=w['data'].values;next(it);header=next(it)
assert list(header)==['unit code','year']+cfg['dataCodes'] and len(header)==121
seen=set();numeric=missing=0;actual_sums=defaultdict(list);periods=defaultdict(set)
for row in it:
 key=row[:2];assert key in expected and key not in seen;seen.add(key);periods[key[1]].add(key[0])
 for code,v in zip(header[2:],row[2:]):
  e=expected[key][code];assert v==e,(key,code,v,e)
  if v=='n/a':missing+=1
  else:assert isinstance(v,(int,float));numeric+=1;actual_sums[code].append(v)
assert seen==set(expected) and all(len(c)==193 for c in periods.values())
assert numeric==report['NumericValues'] and missing==report['MissingValues']
for code,vs in expected_sums.items():assert math.fsum(vs)==math.fsum(actual_sums[code])
fw=list(w['framework'].iter_rows(min_row=1,max_row=len(cfg['framework']),max_col=24,values_only=True))
for i,(actual,exp) in enumerate(zip(fw,cfg['framework']),1):assert list(actual)==exp,(i,[(j,a,e) for j,(a,e) in enumerate(zip(actual,exp)) if a!=e])
bycode={r[0]:r for r in fw[1:]};assert len(bycode)==147
for code,row in bycode.items():
 visited=set();cursor=code
 while cursor:
  assert cursor in bycode and cursor not in visited,(code,cursor)
  visited.add(cursor);cursor=bycode[cursor][4]
assert w['levels']['C4'].value=='x' and w['indice']['D2'].value==2026
assert not set(cfg['missingNormalized'])&set(header)
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda s:'{'+S+'}'+s
def parts(z):
 rel={r.get('Id'):r.get('Target') for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
 return {s.get('name'):(lambda a:a.lstrip('/') if a.startswith('/') else posixpath.normpath('xl/'+a))(rel[s.get('{'+R+'}id')]) for s in E.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
with zipfile.ZipFile(out) as z,zipfile.ZipFile(base) as old:
 paths=parts(z);changed={paths[n] for n in ['framework','data','levels','indice','Comments']}|{'xl/styles.xml','xl/workbook.xml'};preserved=0
 for n in old.namelist():
  if n not in changed:assert z.read(n)==old.read(n),n;preserved+=1
 styles=E.fromstring(z.read('xl/styles.xml'));fills=styles.find(q('fills'));xfs=styles.find(q('cellXfs'));framework=E.fromstring(z.read(paths['framework']))
 for row in framework.find(q('sheetData')):
  rn=int(row.get('r'))
  if rn==1:continue
  code=fw[rn-1][0];color='FFC6EFCE' if code in cfg['new'] else 'FFFFC7CE' if code in cfg['absent'] else None
  if color:
   assert len(row)==24
   for c in row:
    fill=fills[int(xfs[int(c.get('s','0'))].get('fillId'))];assert fill.find(q('patternFill')+'/'+q('fgColor')).get('rgb')==color,(code,c.get('r'))
 # Preserve workbook metadata and styles for an actual saved-file visual check.
 with zipfile.ZipFile(t/'visual-check.xlsx','w',zipfile.ZIP_DEFLATED) as v:
  for entry in z.infolist():
   content=z.read(entry.filename)
   if entry.filename==paths['data']:
    doc=E.fromstring(content);sd=doc.find(q('sheetData'))
    for rr in list(sd):
     if int(rr.get('r'))>8:sd.remove(rr)
    doc.find(q('dimension')).set('ref','A1:DQ8');content=E.tostring(doc,encoding='UTF-8',xml_declaration=True,standalone=True)
   v.writestr(entry,content)
errors=[]
for sh in b:
 if sh.title in ['data scaled','countries']:
  for row in sh:
   for c in row:
    if c.data_type=='e' or (isinstance(c.value,str) and c.value.startswith('=') and '#ref!' in c.value.lower()):errors.append(f'{sh.title}!{c.coordinate}')
report.update(Validation='PASS',VerifiedNumericValues=numeric,VerifiedMissingValues=missing,VerifiedRows=len(seen),PreservedWorkbookParts=preserved,SourceRowsBySheet=dict(counts),PreexistingErrorsPreserved=errors,Output=out.name,OutputSHA256=hashlib.sha256(out.read_bytes()).hexdigest(),AuthoringMethod='Artifact Tool-authored metadata, exact source numeric literals and native template XML preservation for large score table.')
rp.write_text(json.dumps(report,indent=2),encoding='utf-8')
print(json.dumps({k:report[k] for k in ['Validation','VerifiedNumericValues','VerifiedMissingValues','VerifiedRows','PreservedWorkbookParts','SourceRowsBySheet','PreexistingErrorsPreserved']}))
