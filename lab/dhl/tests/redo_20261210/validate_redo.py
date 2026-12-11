import json,hashlib,zipfile,posixpath,re,shutil,collections,sys
from pathlib import Path
from lxml import etree as E
import openpyxl
RUN=Path(__file__).resolve().parent;D=RUN.parents[1];p=json.loads((RUN/'plan.json').read_text(encoding='utf-8'));candidate=RUN/'prepared.xlsx';target=Path(p['output'])
path=candidate if '--publish' in sys.argv else target
w=openpyxl.load_workbook(path,data_only=False);b=openpyxl.load_workbook(p['base'],data_only=False);s=openpyxl.load_workbook(p['source'],data_only=False)
import unicodedata
norm=lambda v:' '.join(unicodedata.normalize('NFKC',str(v)).casefold().split())
lookup={norm(r[6]):r[3] for r in b['countries'].iter_rows(min_row=2,values_only=True) if r[6]};lookup.update({norm(k):v for k,v in p['aliases'].items()})
expected={};evidence={};sourcepositions=0
for name,code in p['source_map'].items():
 sh=s[name];headers=[c.value for c in sh[1]];boundary=headers.index(headers[1],2);assert headers[1:boundary]==headers[boundary:]
 for ri,row in enumerate(sh.iter_rows(min_row=2,values_only=True),2):
  country=lookup[norm(row[0])]
  for ci,y in enumerate(headers[1:boundary],2):
   k=(country,y,code);assert k not in expected;v=row[ci-1];expected[k]='n/a' if v is None else v;evidence[k]=f'{name}!{openpyxl.utils.get_column_letter(ci)}{ri}';sourcepositions+=1
headers=[w['data'].cell(2,c).value for c in range(3,18)];assert headers==p['codes']
actual={};rowkeys=[]
for row in w['data'].iter_rows(min_row=3,values_only=True):
 if row[0] is None:assert all(v is None for v in row);continue
 rowkeys.append((row[0],row[1]))
 for code,v in zip(headers,row[2:17]):
  k=(row[0],row[1],code);assert k not in actual;actual[k]=v
assert len(rowkeys)==len(set(rowkeys))==4320 and len({c for c,y in rowkeys})==180
assert {y for c,y in rowkeys}==set(range(2001,2025))
for k,v in expected.items():assert actual[k]==v,(k,actual[k],v)
for k,v in actual.items():
 if k not in expected:assert v=='n/a',k
assert sum(isinstance(v,(int,float)) for v in actual.values())==25677
assert sum(v=='n/a' for v in actual.values())==39123
fw={};siblings=collections.defaultdict(list);new=set(p['new_codes']);removed={r['code'] for r in p['removed']}
for ri,row in enumerate(w['framework'].iter_rows(min_row=2,values_only=True),2):
 if row[0] is None:assert all(x is None for x in row);continue
 assert row[0] not in fw;fw[row[0]]=row;siblings[row[4]].append(row[5])
 colors={w['framework'].cell(ri,c).fill.fgColor.rgb for c in range(1,22)}
 if row[0] in new:assert colors=={'FFC6EFCE'},(row[0],colors)
 else:assert 'FFFFC7CE' not in colors and '00FFC7CE' not in colors and 'FFC6EFCE' not in colors
 if row[3]!='Indicator':assert row[13]=='score' and row[15]==0 and row[16]==100
 else:assert row[20]=='No indicator observations in supplied workbook. See Comments.'
assert len(fw)==56 and removed.isdisjoint(fw)
assert [list(row[:21]) for row in fw.values()]==p['framework']
assert {k for k,r in fw.items() if r[3]=='Indicator'}=={f[0] for f in p['framework'] if f[3]=='Indicator'}
for code,row in fw.items():
 seen=set();cur=code
 while cur:
  assert cur in fw and cur not in seen;seen.add(cur);cur=fw[cur][4]
for values in siblings.values():assert sorted(values)==list(range(1,len(values)+1))
assert all(fw[f'D{i}'][4]==('C1' if i<=4 else 'C2') for i in range(1,9))
assert all(fw[f'P{i}'][4]=='DHL' for i in range(1,5))
assert w['indice']['K2'].value==b['indice']['K2'].value==p['protected_description']
for sn,edits in p['edits'].items():
 for addr,value in edits.items():assert w[sn][addr].value==value
assert w['levels']['C5'].value is None and all(w['levels'].cell(r,3).value=='x' for r in range(2,5))
assert w.defined_names['indicators'].attr_text=='framework!$A$2:$A$57';assert w['data'].freeze_panes=='C3'
assert w['data scaled']['C3'].value is None and w['data scaled']['D3'].value is None
assert [w['Comments'].cell(r,1).value for r in range(4,len(p['notes'])+4)]==p['notes']
for row in w['categories']:
 for c in row:assert c.value not in removed
for hp,h in p['hashes'].items():assert hashlib.sha256(Path(hp).read_bytes()).hexdigest()==h
assert w.sheetnames==b.sheetnames
for bs in b:
 if bs.title in ['framework','data','Comments']:continue
 for row in bs:
  for c in row:
   if bs.title=='data scaled' and c.coordinate in ['C3','D3']:continue
   if c.coordinate not in p['edits'].get(bs.title,{}):assert c.value==w[bs.title][c.coordinate].value,(bs.title,c.coordinate)
for addr in ['G2','H2','I2']:assert w['indice'][addr].value==w['indice'][addr].hyperlink.target
with zipfile.ZipFile(p['base']) as bz,zipfile.ZipFile(path) as z:
 assert z.testzip() is None and set(z.namelist())==set(bz.namelist())
 for name in z.namelist():
  if any(k in name for k in ['comments','customXml','drawings']):assert z.read(name)==bz.read(name),name
  if name.endswith('.xml') or name.endswith('.rels'):E.fromstring(z.read(name))
  if name.endswith('.rels'):
   folder='' if name=='_rels/.rels' else posixpath.dirname(posixpath.dirname(name))
   for rel in E.fromstring(z.read(name)):
    if rel.get('TargetMode')!='External':assert posixpath.normpath('/'+folder+'/'+rel.get('Target')).lstrip('/') in z.namelist(),(name,rel.get('Target'))
if '--publish' in sys.argv:
 previous=RUN/'previous';previous.mkdir(exist_ok=True)
 for name in [target.name,target.with_suffix('.report.json').name,'conversion-plan.json','source-audit.json','README.md','prepare-dhl.py','build-dhl.mjs','validate-dhl.py']:
  f=D/name
  if f.exists() and not (previous/name).exists():shutil.copy2(f,previous/name)
 shutil.copy2(candidate,target)
 # Reopen the delivered file independently after publishing.
 saved=openpyxl.load_workbook(target,data_only=True);assert saved['indice']['K2'].value==p['protected_description'];assert saved['data']['Q4322'].value==w['data']['Q4322'].value
report={'verdict':'rebuilt and verified; unavailable current components retained','countries':180,'observation_years':[2001,2024],'publication_edition':2026,'country_year_rows':4320,'source_positions_checked':sourcepositions,'supplied_numeric_scores_verified':25677,'saved_n_a_slots':39123,'source_series':7,'aggregate_series':15,'unavailable_split_pillar_series':8,'framework_nodes':56,'indicator_definitions_without_observations':41,'removed':p['removed'],'new_codes':p['new_codes'],'indice_description_unchanged':True,'hashes_unchanged':True,'raw_value_availability':'not established from supplied workbook','native_excel_reopening':'not performed','source_profiles':p['profiles']}
(RUN/'verification.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8');target.with_suffix('.report.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
issues=[
 {'severity':'warning','scope':'Inherited data scaled C3:D3','finding':'Two obsolete example formulas referenced a deleted data scores sheet and cached errors.','action':'Cleared both unused examples. Imported source scores are unchanged.'},
 {'severity':'error','scope':'Prior framework: 39 red rows','finding':'Missing data were marked as removed/unused without checking the current method.','action':'Retain all current components with neutral styling. Remove only nine definitions excluded from current country-level methodology; add nineteen supported definitions.'},
 {'severity':'error','scope':'Prior data D1–D4','finding':'Four combined-pillar score series were attached to depth-only component codes.','action':'User approved P1–P4 for combined scores; D1–D8 preserve split meanings and are n/a where unavailable.'},
 {'severity':'error','scope':'framework type/min/max and raw units','finding':'Seven supplied score scales were not stated; current leaf definitions/units were stale.','action':'All fifteen aggregate nodes have score/0/100. Current indicator metadata state published units or breadth-score scales. No indicator observations are fabricated.'},
 {'severity':'warning','scope':'Data availability: eight split-pillar and 41 indicator series','finding':'Not supplied by the seven-sheet Excel.','action':'Retain current definitions. Eight aggregate columns remain n/a; raw indicator level remains unselected. No fallback is claimed.'},
 {'severity':'warning','scope':'indice D2/E2/G2:I2/L2:M2/O2/S2','finding':'2022 release/citation, 171 entities, old links and incomplete current metadata.','action':'Updated to the verified 2026 report, 180 entities, current links/contact/citation and 41 directional indicator definitions. indice.description is unchanged.'},
 {'severity':'warning','scope':'Framework order, names/ranges and Comments','finding':'Global row order, Breath typo, stale red-retention comments and obsolete dependency ranges.','action':'Sibling order corrected, Breadth name corrected, ranges reconciled, source-cell merges cleaned after restructuring and Comments rebuilt.'},
 {'severity':'informational','scope':'Prior numeric observations','finding':'25,677 supplied numeric scores match the earlier conversion when old D1–D4 columns are interpreted as combined scores.','action':'No source score was rounded, recomputed or rescaled. Source years, ranks and missing markers independently checked.'}]
(RUN/'issues.json').write_text(json.dumps(issues,ensure_ascii=False,indent=2),encoding='utf-8')
lines=['# DHL redo audit — 10 December 2026','','Rebuilt the existing lab conversion from the original source/base and guide. User decisions: retain current methodological components despite unavailable data, and use separate combined-pillar codes while preserving D1–D8 meanings. The previous workbook, report, plan and helpers are backed up in this run’s previous folder.','','## Verified result','','- 180 countries/territories, observation years 2001–2024 and 4,320 country/year rows.','- 25,677 supplied numeric scores independently reconciled, without rounding or rescaling stored values.','- Fifteen aggregate definitions: seven supplied score series plus eight unavailable split-pillar series. The saved aggregate grid has 64,800 slots, including 39,123 n/a cells. Of these, 34,560 are the eight wholly unavailable split series.','- Current framework has 56 nodes: fifteen aggregates and 41 directional country-level indicators across thirteen flow families. The 14th flow type, international patenting, is global-trend only and was not invented as a country indicator.','- Nineteen definitions added in green: P1–P4 and I36–I50. Nine obsolete definitions removed. No current component is red merely because it lacks observations.','- indice.description preserved exactly. Native template annotations, drawings and custom XML preserved.','','## Source and guide treatment','','All seven Excel sheets were inspected afresh. Country names in column A are mapped through the base lookup and 22 reviewed aliases. B:Y are score years 2001–2024 except Information B:I for 2017–2024; repeated year blocks are ranks and were verified as ranks before exclusion. There are no additional raw indicator blocks. The guide’s Breath means Breadth. It maps combined pillar sheets to depth-only codes D1–D4; the user explicitly approved correcting that conflict using P1–P4. The resulting hierarchy retains D1–D4 under Depth and D5–D8 under Breadth. Combined pillars attach to DHL as a parallel aggregate view, not as children of Depth. No aggregate was recomputed.','','The publisher’s 2026 report page links the supplied 2001–2024 dataset and identifies its edition, current authors and citation. Thus indice.latest release is 2026 while data.year preserves observation years. The researcher README explicitly identifies the XLS/CSV measures as country scores, separate from global depth percentages. All aggregate score scales are 0–100 in type/min/max. The external researcher CSV was reviewed for metadata but not imported; its displayed depth/breadth fields appear in another presentation form, so they were not used to invent missing split scores.','','## Current methodological framework','','The 2026 report’s Table 8.1 enumerates thirteen country-level flow families and which enter Breadth; Table 8.4 describes their depth/breadth weights. Published country profiles distinguish outward/inward values and their units. The framework therefore retains 25 depth directional measures and 16 breadth directional measures. These are framework definitions, not imported observations. Raw units are stated for depth variables; breadth distribution measures carry their structured score scales. Raw observations are not supplied, no eligible fallback observations exist in the source, and raw public availability is not fully established. This redo cannot certify complete methodological data coverage.','','| Removed code | Obsolete definition | Reason |','| --- | --- | --- |']
for x in p['removed']:lines.append(f"| {x['code']} | {x['name'].strip()} | Not in the current country-level flow structure |")
lines+=['','## Issues and actions','']
for issue in issues:lines += ['- **'+issue['severity']+' — '+issue['scope']+'**: '+issue['finding']+' '+issue['action']]
lines+=['','## Verification and limits','','Every original source score was freshly read and compared with saved keyed values. Checks cover countries/years/duplicates, exact precision, missing markers, all 56 codes and parents, cycles, sibling order, nineteen green rows, nine removals, current Comments, scale/unit metadata, named ranges, native links, unchanged indice.description, input hashes, unaffected typed content, ZIP/XML and internal relationships. The candidate passed these checks before the canonical output was replaced. Native worksheet/schema and formula checks are run separately; changed ranges are rendered for visual inspection. Calculation mode is Automatic except data tables with iteration enabled (100, 0.001). Native Excel reopening was not tested.','','Source positions checked: '+str(sourcepositions)+'. Source-specific evidence is in source-evidence.json; the full current mapping is plan.json; complete checks and findings are verification.json and issues.json.','','## Official references','','- https://www.dhl.com/global-en/microsites/core/global-connectedness/report.html — 2026 edition, source dataset link and citation.','- https://ultraviolet.library.nyu.edu/records/rm518-hve77 — official NYU report/data record.','- https://ultraviolet.library.nyu.edu/records/rm518-hve77/files/README.txt?download=1 — researcher variable definitions and contact.','- https://www.dhl.com/content/dam/dhl/global/delivered/documents/pdf/dhl-global-connectedness-report-2026-complete.pdf — Section 8, especially Table 8.1 (printed page 93) and Table 8.4 (printed page 98). Direct full-PDF retrieval was unavailable; indexed primary text was used.','- https://www.dhl.com/content/dam/dhl/global/microsites/dhl-nyu/gcr-data/profiles/2026/United-Kingdom_DHL_GCR_2026.pdf — current country-level directional measures/units.']
(RUN/'audit-report.md').write_text('\n'.join(lines)+'\n',encoding='utf-8')
print(json.dumps({k:v for k,v in report.items() if k not in ['source_profiles','removed']},indent=2))
