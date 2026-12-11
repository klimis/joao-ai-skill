import json,hashlib,zipfile,posixpath,re,collections
from pathlib import Path
from lxml import etree as E
import openpyxl
RUN=Path(__file__).resolve().parent;OUT=RUN.parents[1]
plan=json.loads((RUN/'edit-plan.json').read_text(encoding='utf-8'));audit=json.loads((RUN/'audit.json').read_text(encoding='utf-8'))
mapping=json.loads((RUN/'mapping.json').read_text(encoding='utf-8'))
source=Path(mapping['source']);base=Path(mapping['base']);original=Path(mapping['original']);review=OUT/'export_newversion.xlsx'
sw=openpyxl.load_workbook(source,data_only=True);bw=openpyxl.load_workbook(base,data_only=False);rw=openpyxl.load_workbook(review,data_only=False);ew=openpyxl.load_workbook(original,data_only=False)
# Fresh source extraction using original source cells, not the authored matrix.
import unicodedata
def norm(s):return ' '.join(unicodedata.normalize('NFKC',str(s)).replace('’',"'").casefold().split())
lookup={norm(r[6]):r[7] for r in bw['countries'].iter_rows(min_row=2,values_only=True) if r[6]}
lookup.update({norm(k):v for k,v in mapping['country_aliases'].items()})
fw={r[0]:r for r in rw['framework'].iter_rows(min_row=2,values_only=True) if r[0]}
sourceheaders=[sw.active.cell(1,c).value for c in range(3,11)]
expected={};source_evidence={}
for ri,row in enumerate(sw.active.iter_rows(min_row=2,values_only=True),2):
 assert row[0]==2025
 country=lookup[norm(row[1])]
 for ci,h in enumerate(sourceheaders,3):
  code=mapping['headers'][h];k=(country,2026,code);v=float(row[ci-1]);assert k not in expected
  expected[k]=v;source_evidence[k]=f'DataTable!{openpyxl.utils.get_column_letter(ci)}{ri}'
actual={};rowkeys=[]
headers=[rw['data'].cell(2,c).value for c in range(3,11)]
assert headers==plan['codes']
for ri,row in enumerate(rw['data'].iter_rows(min_row=3,values_only=True),3):
 if row[0] is None:assert all(v is None for v in row);continue
 rowkeys.append((row[0],row[1]))
 for ci,c in enumerate(headers,2):
  v=row[ci];assert isinstance(v,(int,float)) and not isinstance(v,bool)
  k=(row[0],row[1],c);assert k not in actual;actual[k]=v
assert len(rowkeys)==len(set(rowkeys))==133
assert actual==expected
assert len(fw)==43 and set(fw)=={f[0] for f in mapping['framework']}
groups=collections.defaultdict(list)
for code,f in fw.items():
 assert f[3] in ['Index','Pillar','Indicator']
 if f[4]:assert f[4] in fw
 seen=set();cur=code
 while cur:
  assert cur not in seen;seen.add(cur);cur=fw[cur][4]
 groups[f[4]].append(f[5])
for values in groups.values():assert sorted(values)==list(range(1,len(values)+1))
for code in plan['codes']:
 f=fw[code];assert f[16]=='score' and f[18]==0 and f[19]==1 and f[11]==1
 assert f[15]==2026 and f[14] is None
for code in plan['missing_leaf_codes']:
 assert fw[code][23]=='Values unavailable in supplied source. See Comments.'
 assert fw[code][15] is None
assert rw['levels']['C2'].value==rw['levels']['C3'].value=='x' and rw['levels']['C4'].value is None
assert rw['indice']['M2'].value==133 and rw['indice']['L2'].value==35 and rw['indice']['D2'].value==2026
assert rw['indice']['K2'].value==ew['indice']['K2'].value
assert rw['data scaled']['C3'].value is None and rw['data scaled']['D3'].value is None
assert rw['countries']['M2'].value==plan['edits']['countries']['M2']['formula']
assert rw.defined_names['indicators'].attr_text=='framework!$A$2:$A$44'
assert rw.defined_names['levels'].attr_text=='levels!$A$2:$A$4'
for addr,target in plan['links'].items():assert rw['indice'][addr].hyperlink.target==target
assert [rw['Comments'].cell(r,1).value for r in range(4,13)]==plan['notes']
# Every input and original is unchanged, and all unrelated typed content is preserved.
for p,h in audit['hashes'].items():assert hashlib.sha256(Path(p).read_bytes()).hexdigest()==h
unintended=[]
for bs in bw:
 rs=rw[bs.title]
 for row in bs:
  for c in row:
   sn=bs.title;addr=c.coordinate
   if sn=='data' and c.row>=3:continue
   if sn=='Comments' and c.row>=3:continue
   if addr in plan['edits'].get(sn,{}):continue
   if c.value!=rs[addr].value:unintended.append((sn,addr,c.value,rs[addr].value))
assert not unintended,unintended
assert rw.sheetnames==bw.sheetnames
N='http://schemas.openxmlformats.org/spreadsheetml/2006/main';ns={'s':N}
preserved=[]
with zipfile.ZipFile(base) as bz,zipfile.ZipFile(review) as rz,zipfile.ZipFile(original) as ez:
 assert rz.testzip() is None
 assert set(bz.namelist())==set(rz.namelist())
 for p in bz.namelist():
  if any(t in p for t in ['comments','threadedComments','persons','customXml','drawings']):
   assert bz.read(p)==rz.read(p),p;preserved.append(p)
 for p in rz.namelist():
  if p.endswith('.xml') or p.endswith('.rels'):E.fromstring(rz.read(p))
  if p.endswith('.rels'):
   root=E.fromstring(rz.read(p));folder='' if p=='_rels/.rels' else posixpath.dirname(posixpath.dirname(p))
   for rel in root:
    if rel.get('TargetMode')=='External':continue
    target=posixpath.normpath('/'+folder+'/'+rel.get('Target')).lstrip('/')
    assert target in rz.namelist(),(p,target)
 basecomment=sum(len(E.fromstring(bz.read(p)).findall('s:commentList/s:comment',ns)) for p in bz.namelist() if re.fullmatch(r'xl/comments\d+\.xml',p))
 origcomment=sum(len(E.fromstring(ez.read(p)).findall('s:commentList/s:comment',ns)) for p in ez.namelist() if 'comment' in p.lower() and p.endswith('.xml') and 'thread' not in p.lower())
 native_missing=[p for p in bz.namelist() if ('customXml' in p or 'threadedComments' in p or 'persons' in p or p=='xl/drawings/drawing1.xml') and p not in ez.namelist()]
verification={'reviewed_file':str(review),'verdict':'corrected supplied aggregate dataset; base-indicator data unavailable','countries':133,'release':2026,'source_values':1064,'matched_numeric_values':len(actual),'missing':0,'mismatch':0,'extra':0,'duplicates':0,'framework_nodes':43,'base_indicators_without_supplied_values':35,'base_indicators_without_supplied_country_values':4655,'removed_components':[],'added_components':[],'fallback_indicators':[],'input_hashes_unchanged':True,'unintended_typed_changes':unintended,'preserved_native_parts':preserved,'native_annotations':basecomment,'original_annotations':origcomment,'original_missing_native_parts':native_missing,'native_excel_reopening':'not performed'}
(RUN/'verification.json').write_text(json.dumps(verification,ensure_ascii=False,indent=2),encoding='utf-8')
issues=[]
def issue(id,severity,scope,actual,expected,evidence,status,classification):
 issues.append({'id':id,'severity':severity,'scope':scope,'original_actual':actual,'expected_or_correction':expected,'evidence':evidence,'status':status,'classification':classification})
issue('CGGI-001','critical','data; 16 countries / 128 numeric values',audit['missing_countries'],'All 133 supplied countries and 1,064 scores','Full independent source-cell comparison in value-comparison.json','fixed','converter error')
issue('CGGI-002','critical','data!B3:B119; indice!D2; 936 original score keys','2025 labels applied to 2026 scores','Use 2026 for all 133 reviewed rows and release metadata','Source says 2025, but 133-country scope and Singapore 0.884 match publisher 2026 profile; explicit user confirmation','fixed','source mislabelling propagated by converter')
issue('CGGI-003','error','35 base indicators / 4,655 country-indicator slots','No indicator observations or raw units in the supplied aggregate-only source','Retain all current indicator definitions and document unavailable raw values/units; do not infer non-publication or invent fallbacks','All source sheets inspected: only DataTable with eight aggregate scores. Current official framework retains all 35 indicators. Full raw/normalised dataset not supplied.','unresolved source limitation','source availability')
issue('CGGI-004','error','indice!M2, framework!C2','117 entities; framework description says 120','133 entities and current framework description. Preserve indice.description unchanged.','133 unique source countries; publisher 2026 coverage; explicit user rule protecting indice.description','fixed','converter omission / inherited framework description')
issue('CGGI-005','warning','framework!F2:F44','Global order rather than sequential sibling order','Sequential order inside each parent using current published hierarchy, retaining stable codes','Template F1 annotation and current official Design of the Index hierarchy','fixed','inherited base defect')
issue('CGGI-006','warning','framework!O2:P44','2025-specific frontier prose and historical base-indicator reference years','2026 aggregate reference year; remove unsupported current-edition assertions and leave unestablished indicator reference years blank','Base metadata refer to previous edition; current technical annex is gated and not supplied','fixed; detailed current metric/reference-year metadata remains unavailable','inherited stale metadata')
issue('CGGI-007','error','indice!H2 and O2','Stale/inaccessible 2025 report URL; website URL in email field','Current 2026 report access link and published info@chandlergovernmentindex.com email, with matching native links','Official Resources page and FAQ contact email','fixed','inherited base defect')
issue('CGGI-008','warning','Comments body','No current audit notes','Replace old body with current coverage, release decision, missing indicators, zero removals and useful corrections','Explicit current-run Comments requirement','fixed','converter omission')
issue('CGGI-009','warning','data scaled!C3:D3','Two formulas contain data!#REF!','Clear obsolete broken examples without rescaling source values','Same broken examples in base; scaling tab says IT performs scaling','fixed','inherited base defect')
issue('CGGI-010','warning','countries!M2','VLOOKUP on empty L2','Guard blank input; retain exact lookup for populated input','Native base helper formula; blank and Azerbaijan engine checks','fixed','inherited base defect')
issue('CGGI-011','warning','Native workbook package',{'missing_parts':native_missing,'retained_plain_annotations':origcomment},'Restore original template custom XML, native drawing, threaded comments and persons; preserve existing annotations','ZIP inventory of source/base/export; final native parts retained byte-for-byte','fixed','converter preservation error')
issue('CGGI-012','warning','categories!B22:B26 hyperlink targets','2024-2029 labels still target 2019-2024 policy pages','Report inherited unrelated links; preserve category selections/content in this audit','Base and export contain identical mismatched-era category hyperlink targets','reported; preserved outside data correction scope','inherited template support links')
issue('CGGI-013','informational','data; all 936 original numeric values','No existing numeric mismatches','Preserve source values without rounding or rescaling','Every typed source/export value independently compared; zero extra values or duplicate observations','verified','completed check')
issue('CGGI-014','informational','framework; all 43 definitions','All 35 indicator definitions remain current','No pruning or green new rows; no fallback flags because no indicator values are imported','Current publisher hierarchy independently confirms framework; absence of source observations does not prove a node unused','verified','methodology / framework scope')
issue('CGGI-015','informational','base/source nominal 2025 overlap','744 differing score cells under the original source year label','These are not treated as 2025 numeric errors or silently merged; reviewed source is assigned 2026, with original base preserved','Full base-source-differences.json; explicit release correction eliminates same-release overlap','documented','different editions / source mislabelling')
issue('CGGI-016','informational','indice!K2 (description)','Original text describes 120 governments','Restore and preserve the original export description exactly. Current coverage remains 133 in indice!M2 and data; disclose the wording difference in Comments.','User instruction: never update indice.description; saved value equals original export value','preserved by explicit user instruction','protected metadata')
(RUN/'issues.json').write_text(json.dumps(issues,ensure_ascii=False,indent=2),encoding='utf-8')
audit['reviewed']=verification;audit['release_decision']={'source_label':2025,'saved_label':2026,'basis':'publisher evidence and explicit user confirmation'}
(RUN/'audit.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2),encoding='utf-8')
lines=['# CGGI independent audit — output/v2','','**Original verdict: critical coverage and release-label errors. Reviewed copy: supplied aggregate scores corrected and reconciled; base-indicator data remains unavailable.**','','## Scope and evidence','','The greatest numeric output version is v2. The original export.xlsx is assessed separately from export_newversion.xlsx. All input/source and input/base workbooks were inspected. The only local guide, input/user/guide.txt, is empty (0 bytes). The source contains one sheet, DataTable, with 133 country rows and eight score series; no ranks, breakdowns, raw indicators, units or historical editions are present. All 14 native template tabs, their instructions, metadata, hierarchy, lookups, annotations and formulas were inspected. Producer PASS/valid claims were assessed only after independent mapping.','','Source: '+str(source),'','Base: '+str(base),'','## Complete observation comparison','','| Measure | Original v2 | Reviewed copy |','| --- | ---: | ---: |','| Countries | 117 | 133 |','| Release labels | 2025 (incorrect) | 2026 (user confirmed) |','| Numeric scores | 936 | 1,064 |','| Existing numeric values matching source | 936 | 1,064 |','| Missing supplied numeric values | 128 | 0 |','| Mismatched / extra numeric values | 0 / 0 | 0 / 0 |','| Duplicate observations | 0 | 0 |','| Framework nodes | 43 | 43 |','| Base indicators without supplied observations | 35 | 35 |','','Numeric comparison is exact after parsing source numeric strings as numbers. The 936 matched original values have wrong edition keys: matching their numeric content does not validate their 2025 labels. All 133 reviewed rows use 2026. There are 4,655 unavailable base-indicator country slots (133 × 35), separate from the 128 omitted supplied aggregate scores. No all-n/a indicator columns or fabricated values were added.','','Missing countries restored: '+', '.join(audit['missing_countries'])+'.','','## Release decision and source limitations','','The supplied source labels all 133 rows 2025. The official current data table is explicitly 2026; the Singapore profile gives 2026 and 0.884, matching supplied C2. The official FAQ explains 13 added countries in 2026 and revised historical data. The user explicitly instructed: “Use 2026, following the publisher evidence”. This audit corrects the edition labels and metadata while preserving the original input. It does not claim a complete independently downloaded comparison with every live publisher score.','','CGGI is a composite index: one overall index, seven pillars and 35 base indicators. The overall and pillar scores use type=score, min=0, max=1. These were already correct in the original and need no duplicate scale prose or raw unit. All base indicators remain in the current official hierarchy. Their observations and individual units are absent from the supplied aggregate-only file. The publisher describes public underlying data sources and displays indicator scores, so absence from this workbook is not proof raw values are unpublished. The 2026 full report/technical annex access pages require form submission; no form was submitted or gated resource bypassed. A direct host download of the public table failed DNS resolution; no partial external numeric dataset was used. No fallback is claimed, and no normalised values are substituted without establishing eligibility. Indicator level remains unselected, as it has no imported data. These limitations prevent certification of complete required base-indicator coverage.','','Affected base-indicator codes: '+', '.join(plan['missing_leaf_codes'])+'.','','All 43 framework definitions remain required. Removed components: 0. New components: 0. No red rows or new green highlights are warranted. The legacy stable code HRP_10 continues to mean Price Stability under HPR; it was not renamed solely to regularise its prefix.','','## Findings and disposition','']
for i in issues:
 lines += [f"### {i['id']} — {i['severity']} — {i['status']}",'','Scope: '+i['scope']+'.','', 'Classification: '+i['classification']+'.','','Original / finding: '+json.dumps(i['original_actual'],ensure_ascii=False)+'.','','Expected / action: '+i['expected_or_correction']+'.','','Evidence: '+i['evidence']+'.','']
lines += ['## Verification and preservation','','- Source, base, original export and guide hashes remain unchanged. Producer logs/reports are preserved.','- Fresh saved-file reopening reconciled every one of the 1,064 source score values, stable countries and approved 2026 keys. Zero missing, extra, duplicate or mismatched aggregate observations remain. Zero is numeric and distinct from missing.','- All 43 unique framework codes, parent chains, cycles, supported levels, sibling sequences, direction, eight score scales, missing-indicator notes, named-range endpoints and metadata counts were verified. No unused node is identified, and no stale removed code is possible.','- Every unrelated typed cell equals the native base. Data from older base editions were not copied into the current release. Native template annotations, drawings, threaded comments/persons and custom XML were preserved byte-for-byte. Other validations, styles and relationships remain in the native base package.','- ZIP integrity, XML parsing and internal relationship targets passed. Native hyperlink targets agree with authored display text/email. Calculation settings are Automatic except data tables, iterative calculation enabled, 100 iterations and 0.001 maximum change.','- Broken scaling examples were cleared; retained direct-link caches match the first reviewed data row. The country helper is tested separately in memory for blank and populated input. Changed ranges were rendered and visually reviewed. Worksheet schema order/error caches and formula checks are run separately.','- Native Microsoft Excel reopening and recalculation were not performed. Artifact rendering, typed-reader reopening, formula checks and ZIP checks do not prove native Excel application behaviour.','','## Producer claim assessment','','The producer warned of 16 unmapped entities but still labelled its reduced export valid. All omissions are legitimate countries resolvable through the base lookup and reviewed aliases. Its structural preservation claim did not detect lost custom XML, native drawing and threaded comments/persons. Its release-year claim relied only on the wrong source year column. Numeric values it did export are verified correct.','','## Evidence files','','- audit.json: original counts, hashes, release decision and reviewed verification.','- issues.json: complete machine-readable findings.','- mapping.json and value-comparison.json: independent header/country mappings and full source-cell comparisons.','- base-source-differences.json: all 744 nominal-label differences from the old base, not treated as like-for-like release revisions.','- verification.json: full saved-file reconciliation and preservation checks.','- engine-checks.json: in-memory blank/populated country lookup checks.','','## Official references','','- https://chandlergovernmentindex.com/data-table/ — live table explicitly identifies 2026.','- https://chandlergovernmentindex.com/countries/singapore/ — 2026 profile, score 0.884 and 0–1 indicator/pillar scale.','- https://chandlergovernmentindex.com/design-of-the-index/ — composite structure, current 35 indicators and published ordering.','- https://chandlergovernmentindex.com/faq/ — 133 countries, 2026 scope changes, historical revisions, public source criteria and contact email.','- https://chandlergovernmentindex.com/download-resource/?file=10256 — official 2026 report access page.','- https://chandlergovernmentindex.com/download-resource/?file=10259 — official 2026 technical-annex access page.']
(RUN/'audit-report.md').write_text('\n'.join(lines)+'\n',encoding='utf-8')
print(json.dumps({k:v for k,v in verification.items() if k not in ['preserved_native_parts','original_missing_native_parts']},indent=2))

