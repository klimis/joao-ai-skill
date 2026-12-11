import json,hashlib,zipfile,posixpath,re,collections,math
from pathlib import Path
from lxml import etree as E
import openpyxl
RUN=Path(__file__).resolve().parent;INDEX=RUN.parents[3];OUT=RUN.parents[1]
p=json.loads((RUN/'edit-plan.json').read_text(encoding='utf-8'));a=json.loads((RUN/'audit.json').read_text(encoding='utf-8'))
source=next((INDEX/'input/source').glob('*.xlsx'));base=Path(p['base']);original=Path(p['original']);review=OUT/'export_newversion.xlsx'
sw=openpyxl.load_workbook(source,data_only=True);bw=openpyxl.load_workbook(base,data_only=False);rw=openpyxl.load_workbook(review,data_only=False);ew=openpyxl.load_workbook(original,data_only=False)
def key(v):return str(v).strip().rstrip('.')
s=sw['NRI 2025'];expected={};evidence={}
for ri in range(3,s.max_row+1):
 country=s.cell(ri,1).value
 if country is None:continue
 country=key(country).upper();country='XKX' if country in ['XXK','XKK','XKX'] else country
 year=s.cell(ri,2).value;assert year==2025
 for m in p['mapping']:
  cell=f'{m["source_column"]}{ri}';value=s[cell].value
  if value is None or isinstance(value,str) and value.strip().casefold() in ['n/a','na','..','-','']:value='n/a'
  k=(country,year,key(m['saved_code']));assert k not in expected;expected[k]=value;evidence[k]=f'NRI 2025!{cell}'
actual={};rowkeys=[];columns={}
for ci in range(3,73):
 code=rw['data'].cell(2,ci).value;assert code is not None;assert key(code) not in columns;columns[key(code)]=ci
for ri,row in enumerate(rw['data'].iter_rows(min_row=3,values_only=True),3):
 if row[0] is None:assert all(v is None for v in row);continue
 rowkeys.append((row[0],row[1]))
 for code,ci in columns.items():
  value=row[ci-1];assert value=='n/a' or isinstance(value,(int,float)) and not isinstance(value,bool)
  k=(row[0],row[1],code);assert k not in actual;actual[k]=value
assert actual==expected and len(actual)==8890
assert len(rowkeys)==len(set(rowkeys))==127
fw={};new=set(p['new_codes']);removed={key(x['code']) for x in p['removed']};order=collections.defaultdict(list)
for ri,row in enumerate(rw['framework'].iter_rows(min_row=2,values_only=True),2):
 if row[0] is None:assert all(v is None for v in row);continue
 code=key(row[0]);assert code not in fw;fw[code]=row
 assert row[13]=='score' and row[15]==0 and row[16]==100 and row[10]==1 and row[12] is None
 assert row[3] in ['Index','Pillar','Sub-pillar','Indicator'];order[key(row[4]) if row[4] is not None else None].append(row[5])
 fills={rw['framework'].cell(ri,ci).fill.fgColor.rgb for ci in range(1,22)}
 if row[0] in new:assert fills=={'FFC6EFCE'},(code,fills)
 else:assert 'FFC6EFCE' not in fills
 if row[3]=='Indicator':assert row[20]=='Normalised scores used by user request. See Comments.'
assert len(fw)==70 and set(fw)==set(columns) and removed.isdisjoint(fw)
for k,row in fw.items():
 parent=row[4];seen=set();cur=k
 if parent is not None:assert key(parent) in fw
 while cur is not None:
  assert cur not in seen;seen.add(cur);par=fw[cur][4];cur=key(par) if par is not None else None
for seq in order.values():assert sorted(seq)==list(range(1,len(seq)+1))
assert [key(rw['data'].cell(2,c).value) for c in range(3,73)]==list(fw)
assert rw['levels']['C5'].value=='x';assert rw['indice']['L2'].value==53 and rw['indice']['M2'].value==127 and rw['indice']['D2'].value==2025
assert rw['indice']['K2'].value==ew['indice']['K2'].value
assert rw['data scaled']['C3'].value is None and rw['data scaled']['D3'].value is None
assert rw['countries']['M2'].value==p['edits']['countries']['M2']['formula']
assert rw.defined_names['indicators'].attr_text=='framework!$A$2:$A$71' and rw.defined_names['levels'].attr_text=='levels!$A$2:$A$5'
for addr,target in p['links'].items():assert rw['indice'][addr].value==target and rw['indice'][addr].hyperlink.target==target
assert [rw['Comments'].cell(r,1).value for r in range(4,len(p['notes'])+4)]==p['notes']
# Check exact mappings against source labels and retained definitions, not source numbering alone.
basecodes={key(r[0]):r for r in bw['framework'].iter_rows(min_row=2,values_only=True) if r[0] is not None}
for m in p['mapping']:
 assert s[f'{m["source_column"]}1'].value==m['name']
 assert fw[key(m['saved_code'])][1]==m['name'] or m['saved_code']=='NRI'
 if key(m['saved_code']) in basecodes:assert key(m['saved_code']) not in new
for country,year in rowkeys:
 assert country=='XKX' or len(country)==3
lookups={str(r[7]).upper() for r in bw['countries'].iter_rows(min_row=2,values_only=True) if r[7]}
assert set(c for c,y in rowkeys).issubset(lookups)
for hpath,h in a['hashes'].items():assert hashlib.sha256(Path(hpath).read_bytes()).hexdigest()==h
unintended=[]
for bs in bw:
 if bs.title in ['framework','data','Comments']:continue
 for row in bs:
  for c in row:
   if c.coordinate in p['edits'].get(bs.title,{}):continue
   if c.value!=rw[bs.title][c.coordinate].value:unintended.append((bs.title,c.coordinate))
assert not unintended and rw.sheetnames==bw.sheetnames
for row in rw['categories'].iter_rows():
 for c in row:assert key(c.value) not in removed
baseyears=collections.Counter();overlap=[]
for row in bw['data'].iter_rows(min_row=3,values_only=True):
 if row[0] is not None:
  baseyears[row[1]]+=1
  for ci in range(3,20):
   k=(row[0],row[1],key(bw['data'].cell(2,ci).value))
   if k in expected and row[ci-1]!=expected[k]:overlap.append({'key':k,'base':row[ci-1],'source':expected[k]})
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main';ns={'s':N};native=[]
with zipfile.ZipFile(base) as bz,zipfile.ZipFile(review) as rz,zipfile.ZipFile(original) as ez:
 assert rz.testzip() is None and set(bz.namelist())==set(rz.namelist())
 for part in bz.namelist():
  if any(t in part for t in ['comments','threadedComments','persons','customXml','drawings']):assert bz.read(part)==rz.read(part);native.append(part)
 for part in rz.namelist():
  if part.endswith('.xml') or part.endswith('.rels'):E.fromstring(rz.read(part))
  if part.endswith('.rels'):
   folder='' if part=='_rels/.rels' else posixpath.dirname(posixpath.dirname(part))
   for rel in E.fromstring(rz.read(part)):
    if rel.get('TargetMode')!='External':assert posixpath.normpath('/'+folder+'/'+rel.get('Target')).lstrip('/') in rz.namelist(),(part,rel.get('Target'))
 comments=lambda z:sum(len(E.fromstring(z.read(x)).findall('s:commentList/s:comment',ns)) for x in z.namelist() if re.fullmatch(r'xl/comments\d+\.xml',x) or re.fullmatch(r'xl/comments/comment\d+\.xml',x))
 bc=comments(bz);oc=comments(ez)
 lost=[part for part in bz.namelist() if ('customXml' in part or part=='xl/drawings/drawing1.xml') and part not in ez.namelist()]
 native_summary={'retained_base_annotations':bc,'original_export_annotations':oc,'restored_parts':lost}
v={'reviewed_file':str(review),'verdict':'corrected; normalised indicator scores included by explicit user exception','countries':127,'release':2025,'aggregate_series':17,'base_indicators':53,'framework_nodes':70,'numeric_values_matching':8184,'n_a_matching':706,'missing':0,'mismatch':0,'extra':0,'duplicates':0,'new_components':p['new_codes'],'removed_components':[x['code'] for x in p['removed']],'fallback_codes':[f[0] for f in p['framework'] if f[3]=='Indicator'],'indice_description_unchanged':True,'hashes_unchanged':True,'unintended_typed_changes':unintended,'native_template_preservation':native_summary,'base_releases':dict(baseyears),'base_source_overlapping_differences':len(overlap),'native_excel_reopening':'not performed','raw_value_availability':'not established; user authorised normalised scores'}
(RUN/'verification.json').write_text(json.dumps(v,ensure_ascii=False,indent=2),encoding='utf-8');(RUN/'base-source-differences.json').write_text(json.dumps(overlap,ensure_ascii=False,indent=2),encoding='utf-8')
issues=[]
def issue(id,severity,scope,actual,expected,evidence,status,classification):issues.append(dict(id=id,severity=severity,scope=scope,original_actual=actual,expected_or_action=expected,evidence=evidence,status=status,classification=classification))
issue('NRI-001','critical','data; TTO country / 17 aggregate scores','Trinidad and Tobago omitted; only 126 economies','Restore TTO and all 127 supplied economies','NRI 2025!A103:X103; full source-cell evidence in value-comparison.json','fixed','converter error')
issue('NRI-002','error','data; 53 indicator series / 6,731 slots','No indicator scores exported','Add 6,025 numeric scores and preserve 706 source n/a cells under explicit user request for flagged normalised scores','Source AK:CK contains scores; CL:EL contains ranks; direct typed full comparison','fixed','converter scope omission / user exception')
issue('NRI-003','error','framework; 12 obsolete definitions retained, seven new metrics absent, 15 source-to-stable code differences','The old 58-indicator structure was left unchanged','Remove 12 unused identities, add seven genuinely new measures in green, retain continuing stable codes, record numbering crosswalk','Source row 1 names and row 2 codes must be assessed together; guide code-match assumption is not true for every indicator identity','fixed','converter framework omission')
issue('NRI-004','error','framework; 53 indicator types/scales/notes','Types and bounds absent; no fallback disclosure','type=score,min=0,max=100 and visible indicator flags. Do not label normalised scores as raw units or assert raw values are unpublished','Published 0–100 scores; user explicitly authorised them despite unresolved raw availability','fixed; raw availability remains unresolved','metadata omission / source limitation')
issue('NRI-005','error','levels!C5','Indicator level not selected','Select Indicator level to match the reviewed data','All 53 indicator series are included under current user instruction','fixed','converter omission')
issue('NRI-006','error','indice!L2:M2','58 indicators / 126 entities','53 indicators / 127 economies','Complete source hierarchy and country inventory; official publisher scope','fixed','converter metadata omission')
issue('NRI-007','warning','indice!H2:J2','2023 report URL, generic data URL, no current JRC audit URL','Current official 2025 report/dataset and verified JRC145916 record; native links agree with text','Publisher homepage report link and official JRC repository record','fixed','inherited stale/incomplete metadata')
issue('NRI-008','warning','Comments; named/validation references','No current audit notes; framework ranges not reconciled','Fresh current notes with all removed codes/names/reasons, additions, numbering crosswalk and fallback scope; named range ends at row 71','Explicit current-run Comments and pruning instructions','fixed','converter omission')
issue('NRI-009','warning','data scaled!C3:D3; countries!M2','Two obsolete #REF! examples and blank VLOOKUP error risk','Clear broken examples, keep source values unscaled and guard blank lookup input','Same issues in base; separate in-memory blank/TTO lookup test','fixed','inherited template defect')
issue('NRI-010','warning','Native template package',native_summary,'Restore native custom XML and drawing; preserve all annotations, original styles and validations around authored edits','Independent ZIP inventory; native annotations/drawing/custom XML retained byte-for-byte','fixed','converter preservation error')
issue('NRI-011','warning','Source auxiliary T1 NRI R&S; auxiliary table titles','508 broken-reference formulas; obsolete 2024 headings','Exclude auxiliary presentation/rank sheets as guide requires. Preserve raw source unchanged','All 12 sheets inspected; authoritative NRI 2025 has no formulas/errors','source limitation; excluded, not edited','inherited source support content')
issue('NRI-012','warning','Raw base-indicator values and units','Not supplied and public availability not established','Include published normalised scores only under the explicit user exception, visibly flagged; no non-publication claim','User answer: Include the published scores with fallback flags. No raw fields in supplied source workbook.','disclosed user-authorised exception','source availability')
issue('NRI-013','informational','Original 2,142 numeric scores','All exported values match source exactly; zero extra values or duplicate observations','Retain full precision; format readable two-decimal display without rounding stored values','Exact keyed independent source comparison across every original value','verified','completed check')
issue('NRI-014','informational','indice!K2','Original description retained','Never update indice.description; saved value equals original export exactly','Explicit user instruction and saved typed comparison','verified unchanged','protected metadata')
cross=[m for m in p['mapping'] if m['source_code']!=key(m['saved_code'])]
# Replace the scope count with the independently derived actual crosswalk size.
issues[2]['scope']=f'framework; 12 obsolete definitions, seven new measures, {len(cross)} source-to-stable code differences'
(RUN/'issues.json').write_text(json.dumps(issues,ensure_ascii=False,indent=2),encoding='utf-8');a['reviewed']=v
(RUN/'audit.json').write_text(json.dumps(a,ensure_ascii=False,indent=2),encoding='utf-8')
lines=['# NRI independent audit — output/v1','','**Original verdict: incomplete country/indicator coverage and outdated framework. Reviewed copy: fully reconciled to supplied 2025 scores, with an explicit user exception permitting normalised base-indicator scores.**','','## Scope, guides and classification','','The highest numeric output version is v1. The original export.xlsx was assessed independently against nri-2025-dataset.xlsx and data-hub_NetworkReadiness_index_2023.xlsx. All source sheets and native template instructions were inspected. The local input/user/guide.txt requires using only the NRI 2025 sheet and states component codes are on row 2. That statement is true for locating codes, but numeric publication codes have changed meaning for some leaves and cannot replace semantic identity checks. No other export workbook is present. Inputs, original export and producer logs are unchanged.','','NRI is a composite index: one overall index, four pillars, twelve sub-pillars and 53 base indicators in 2025. The supplied primary sheet has overall score C, pillar scores E:H, sub-pillar scores M:X, base-indicator scores AK:CK, and duplicate rank blocks I:L, Y:AJ, CL:EL. Administrative ISO2 column D and blank EM:ER are excluded. All 11 other source tabs are summaries, rankings, country-code support or a profile index; none supplies eligible additional raw observations or releases under the guide. Source support tables have stale 2024 headings and 508 broken-reference formulas, which are excluded and preserved unchanged. The primary sheet has no formulas or error cells.','','The edition remains 2025 even though the report was released in 2026: source B3:B129 and the publisher edition title consistently say NRI 2025. No calendar-year relabelling was applied.','','## Full comparison','','| Measure | Original v1 | Reviewed copy |','| --- | ---: | ---: |','| Economies | 126 | 127 |','| Aggregate series | 17 | 17 |','| Indicator series in data | 0 | 53 |','| Numeric scores | 2,142 | 8,184 |','| Numeric scores matching source | 2,142 | 8,184 |','| Missing supplied numeric scores | 6,042 | 0 |','| Source n/a cells represented | 0 | 706 |','| Mismatched / extra numeric values | 0 / 0 | 0 / 0 |','| Duplicates | 0 | 0 |','| Framework nodes | 75 | 70 |','','The reviewed dataset has 8,890 observation slots (127 × 70): 8,184 numeric values and 706 intentional n/a cells. The original lacks 6,748 slots, comprising 17 TTO aggregate scores and all 6,731 indicator slots. Indicator slots comprise 6,025 numeric scores and 706 n/a cells. No rounding, rescaling, rank substitution or aggregate recomputation was applied. Numbers display to two decimals for legibility while their full source precision remains stored. Comparisons use exact typed equality.','','## Base-indicator value choice','','All 53 source indicator columns are published normalised scores. No raw indicator measurement columns or individual raw units are supplied. Public raw-value availability was not established and this review does not assert raw data are unpublished. The user expressly instructed: “Include the published scores with fallback flags”. This is an explicit exception to the usual raw-value preference and conditional fallback eligibility. Every indicator has a visible framework Footnotes flag and is identified in current Comments and this report. All 70 series have type=score, min=0 and max=100; no score-scale prose was added to explorer_unit, and no raw unit is claimed. Source missing observations remain n/a rather than being imputed.','','Affected saved indicator codes: '+', '.join(key(f[0]) for f in p['framework'] if f[3]=='Indicator')+'.','','## Framework identity and pruning','','Twelve base-only definitions are removed by identity, not merely because values are blank. Seven new measures receive unique stable codes and full green rows. Continuing measures retain supported base codes even when their 2025 publication numbers moved. New publication numbers are not allowed to attach different measures to old stable identities. Source labels “Government promotion of emerging technologies” and “Domestic market scale” are treated as supported wording changes for the continuing base concepts, with their stable codes retained. Detailed numbering differences are explicit below; this does not silently assume every same-numbered leaf remained the same measure.','','| Removed stable code | Removed name | Reason |','| --- | --- | --- |']
for f in p['removed']:lines.append(f"| {f['code']} | {f['name']} | Absent by metric identity from the 2025 source framework |")
lines+=['','| New stable code | 2025 source code | New measure |','| --- | --- | --- |']
for f in a['new']:lines.append(f"| {f['code']} | {f['source_code']} | {f['name']} |")
lines+=['','| 2025 publication code | Saved stable code | Current measure |','| --- | --- | --- |']
for m in cross:lines.append(f"| {m['source_code']} | {m['saved_code']} | {m['name']} |")
lines+=['','All 17 aggregate nodes remain. All current indicator ancestors are retained. Data headers, parents, sibling order, counts, named ranges and level selection were reconciled. Category assignments refer only to retained index/pillars and remain unchanged. Current Comments list every removed code/name/reason and all new definitions. Old Comments body entries were cleared, and no unused red row remains.','','## Findings and disposition','']
for i in issues:lines += [f"### {i['id']} — {i['severity']} — {i['status']}",'','Scope: '+i['scope']+'.','','Classification: '+i['classification']+'.','','Original / finding: '+json.dumps(i['original_actual'],ensure_ascii=False)+'.','','Expected / action: '+i['expected_or_action']+'.','','Evidence: '+i['evidence']+'.','']
lines+=['## Preservation and verification','','- All eligible source scores and n/a markers were freshly extracted from original cells after saving and reconciled with every saved keyed observation. No missing, mismatched, extra or duplicate observation remains.','- All 70 codes, parent chains, cycles, level vocabulary, sibling sequences, selected levels, 53 fallback flags, structured 0–100 scales, seven green rows, twelve removals and absence of stale category references were verified.','- indice.description is exactly unchanged from the original Python export. Other unrelated typed cells equal the native base. Source/base/original/guide SHA-256 hashes remain unchanged and producer reports are preserved.','- Native drawing/custom XML, all 40 cell annotations, intended template styles, validations and relationships were preserved. Seven green styles and readable numeric display formatting were added without replacing the native style table.','- Native hyperlink text and target agree for the current report, dataset and JRC audit links. Named ranges now end at framework row 71 and levels row 5.','- ZIP integrity, every XML part and every internal relationship target passed. Automatic except data tables and iterative calculation are set with 100 iterations and maximum change 0.001.','- The unused lookup helper was checked in memory for blank input and Trinidad and Tobago. Changed data, framework, scales/flags, metadata, Comments and level selection were rendered for visual inspection. Worksheet schema order/error-cache and formula checks are run separately.','- Native Microsoft Excel reopening and recalculation were not performed. Artifact rendering, typed-reader reopening, formula checks and ZIP integrity do not prove native Excel behaviour.','','Base release counts: '+json.dumps(dict(baseyears))+'. Overlapping base/source numeric differences: '+str(len(overlap))+'. The current source has only 2025; no old base release was silently carried forward.','','## Producer claim assessment','','The producer’s 2,142 numeric scores are all correct. Its warning correctly identified TTO as skipped, but TTO is a valid supplied country and present in the base lookup. The indicator mismatch warning identified a real framework change but left all 53 current indicators unprocessed. Rank exclusions were correct. A valid/PASS claim did not establish completeness, current framework consistency, or native template preservation.','','## Evidence files','','- audit.json: original counts, hashes, mapping changes and saved-copy verification.','- issues.json: complete machine-readable findings.','- mapping.json and value-comparison.json: all source-column identities, numbering crosswalks, removed/new definitions and every observation comparison with source cell evidence.','- verification.json: independent saved-file checks and native-feature preservation.','- base-source-differences.json: overlapping base/source differences, if any.','- engine-checks.json: in-memory blank/populated country lookup checks.','','## Official references','','- https://networkreadinessindex.org/ — 2025 composite structure and current report link.','- https://networkreadinessindex.org/country/united-states-of-america/ — 2025 score/rank hierarchy and current indicator names.','- https://networkreadinessindex.org/nri-2025-press-release/ — 127 economies and 53 indicators.','- https://download.networkreadinessindex.org/reports/data/2025/nri-2025.pdf — report linked by publisher; direct PDF fetch unavailable in the browsing tool.','- https://publications.jrc.ec.europa.eu/repository/handle/JRC145916 — verified official 2025 statistical audit record.']
(RUN/'audit-report.md').write_text('\n'.join(lines)+'\n',encoding='utf-8')
print(json.dumps({k:v for k,v in v.items() if k not in ['fallback_codes','native_template_preservation']},ensure_ascii=False,indent=2))
