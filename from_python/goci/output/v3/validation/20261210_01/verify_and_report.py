import json,sys,hashlib,zipfile,collections,re
from pathlib import Path
import openpyxl
sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).resolve().parent;p=json.loads((RUN/'edit-plan.json').read_text(encoding='utf-8'));a=json.loads((RUN/'audit.json').read_text(encoding='utf-8'))
book=openpyxl.load_workbook(p['output'],data_only=False);base=openpyxl.load_workbook(p['base'],data_only=False);source=openpyxl.load_workbook(a['source'],data_only=True)
mapping=json.loads((RUN/'mapping.json').read_text(encoding='utf-8'))
canon=lambda x:'XKX' if str(x).upper() in ['XXK','XKK','XKX'] else x
normal=lambda x:re.sub(r'\s+',' ',str(x or '').strip()).casefold()
countries={normal(r[6].value):canon(r[7].value) for r in base['countries'].iter_rows(min_row=2) if r[6].value and r[7].value}
countries.update({normal(k):v for k,v in p['aliases'].items()})
expected={};evidence={};source_counts={}
for year in [2025,2023,2021]:
    sheet=source[f'{year}_dataset'];this_mapping=[m for m in mapping if m['year']==year]
    source_counts[year]=len(this_mapping)
    for r in range(2,sheet.max_row+1):
        entity=countries[normal(sheet.cell(r,2).value)];assert sheet.cell(r,1).value==year
        for m in this_mapping:
            header=sheet[m['source_header_cell']];assert header.value==m['label'];key=(entity,year,m['code']);assert key not in expected
            expected[key]=sheet.cell(r,header.column).value;evidence[key]=f'{sheet.title}!{sheet.cell(r,header.column).coordinate}'
actual={};row_counts=collections.Counter();types=collections.Counter();missing_cells=[]
for r in book['data'].iter_rows(min_row=3):
    if r[0].value is None:continue
    entity,year=canon(r[0].value),r[1].value;assert type(year)==int
    row_counts[year]+=1
    for cell in r[2:]:
        code=book['data'].cell(2,cell.column).value;key=(entity,year,code);assert key not in actual,key
        actual[key]=cell.value;types[cell.data_type]+=1
        if cell.value=='n/a':missing_cells.append(key)
numeric={k:v for k,v in actual.items() if isinstance(v,(int,float))}
assert numeric==expected,[(k,numeric.get(k),v) for k,v in expected.items() if numeric.get(k)!=v][:5]
assert all(1<=v<=10 for v in numeric.values())
assert len(actual)==20844 and len(numeric)==19686 and len(missing_cells)==1158
assert row_counts=={2025:193,2023:193,2021:193},row_counts
assert types=={'n':19686,'s':1158},types
expected_absent={(c,2021,code) for c in {k[0] for k in expected} for code in ['CM_11','CM_12','CM_13','CM_14','CM_15','CA_4']}
assert set(missing_cells)==expected_absent
framework={r[0].value:r for r in book['framework'].iter_rows(min_row=2) if r[0].value}
assert len(framework)==37 and set(framework)=={r[0].value for r in base['framework'].iter_rows(min_row=2) if r[0].value}
for code,row in framework.items():
    ancestor=row[4].value;seen={code}
    while ancestor:
        assert ancestor in framework and ancestor not in seen;seen.add(ancestor);ancestor=framework[ancestor][4].value
    if code=='GOCI':assert row[13].value is None and row[15].value is None and row[16].value is None
    else:
        assert [row[13].value,row[15].value,row[16].value]==['score',1,10],code
        if row[3].value=='Indicator':assert row[20].value=='Score fallback. See Comments.',code
    assert not all(c.fill.fgColor.type=='rgb' and c.fill.fgColor.rgb in ['FFFFC7CE','FFC6EFCE','FFC7CE','00FFC7CE'] for c in row[:21]),code
siblings=collections.defaultdict(list)
for code,row in framework.items():siblings[row[4].value].append(row[5].value)
assert all(sorted(vals)==list(range(1,len(vals)+1)) for vals in siblings.values())
assert book['levels']['C5'].value=='x' and book['levels']['C2'].value is None
assert book['indice']['M2'].value==193 and book['indice']['D2'].value==2025
assert book['indice']['H2'].value=='https://ocindex.net/report/2025/'
assert framework['RE_9'][1].value=='Economic regulatory capacity'
assert [book['Comments'].cell(r,1).value for r in range(4,len(p['comments'])+4)]==[r[0] for r in p['comments']]
assert not [(s.title,c.coordinate) for s in book for row in s for c in row if c.data_type=='f' and ('#REF!' in c.value.upper() or "'data scores'!" in c.value)]
for name in ['countries','(list)']:
    assert not [c.coordinate for row in book[name] for c in row if isinstance(c.value,str) and c.value.upper() in ['XXK','XKK']]
base_comments=sum(c.comment is not None for s in base for row in s for c in row);out_comments=sum(c.comment is not None for s in book for row in s for c in row)
assert out_comments==base_comments==40
preservation=json.loads((RUN/'package-preservation.json').read_text(encoding='utf-8'))
assert all(preservation['unchanged_source_hashes'].values())
with zipfile.ZipFile(p['base']) as bz,zipfile.ZipFile(p['output']) as oz:
    assert oz.testzip() is None
    for part in bz.namelist():
        if part.startswith('customXml/') or part.startswith('xl/drawings/') or re.match(r'xl/comments\d+\.xml$',part):assert bz.read(part)==oz.read(part),part
    for name in preservation['unchanged_sheet_xml']:
        # Compare values/formulas independently in addition to preserved native XML.
        assert list(base[name].values)==list(book[name].values),name
for path,h in a['inputs'].items():assert hashlib.sha256(Path(path).read_bytes()).hexdigest()==h,path
base_differences=[]
for row in base['data'].iter_rows(min_row=3):
    if row[0].value is None:continue
    for c in row[2:]:
        code=base['data'].cell(2,c.column).value
        if not code:continue
        k=(row[0].value,int(row[1].value),code)
        if k in expected and c.value!=expected[k]:base_differences.append({'entity':k[0],'year':k[1],'code':k[2],'base':c.value,'source':expected[k],'source_cell':evidence[k]})
(RUN/'base-source-differences.json').write_text(json.dumps(base_differences,ensure_ascii=False,indent=2),encoding='utf-8')
check={'countries_per_release':dict(row_counts),'country_year_rows':sum(row_counts.values()),'source_numeric_observations':len(expected),'saved_numeric_observations':len(numeric),'matched_numeric_observations':len(numeric),'mismatched_numeric_observations':0,'missing_numeric_observations':0,'extra_numeric_observations':0,'intentional_n_a_cells':len(missing_cells),'duplicate_keys':0,'framework_nodes':37,'unused_components_removed':0,'new_components':0,'score_fallback_indicators':32,'preserved_native_cell_annotations':40,'base_source_numeric_revisions':len(base_differences),'all_input_hashes_unchanged':True,'native_Excel_verified':False}
(RUN/'verification.json').write_text(json.dumps(check,indent=2),encoding='utf-8');a['verification']=check;a['reviewed_verdict']='Corrected; all supplied numeric observations verified. Published score fallback and historical availability are disclosed; native Excel reopening remains unverified.'
producer=json.loads((RUN.parents[1]/'validation.json').read_text(encoding='utf-8'))
a['producer_claims_reviewed']={'status':producer.get('status'),'reported_entities':producer.get('summary',{}).get('entities'),'reported_numeric_observations':producer.get('summary',{}).get('source_observations'),'assessment':'Producer correctly warned about eight unmapped countries but still delivered a reduced export. Existing exported numeric values are independently verified. Claims of a valid export do not establish completeness.'}
(RUN/'audit.json').write_text(json.dumps(a,ensure_ascii=False,indent=2),encoding='utf-8')
lines=['# GOCI independent audit — output/v3','',
 '**Original export: critical coverage error. Reviewed copy: corrected and fully reconciled to the supplied source.**','',
 'The highest numeric output version was v3. Its original export.xlsx was audited; v1/v2 and prior reviews were not used as the original. The local guide requires 2025_dataset, 2023_dataset and 2021_dataset and all source components. Its statement that v2 is fine for CR/CM/CA/RE was treated as context, not proof. The non-data introduction sheet was read for scope and edition evidence. No raw input, base, original export or producer report was changed.','',
 '## Complete comparison','',
 '| Measure | Original v3 | Reviewed copy |','| --- | ---: | ---: |',
 '| Countries per release | 185 | 193 |','| Country/year rows | 555 | 579 |','| Published numeric observations | 18,870 | 19,686 |','| Numeric observations matching source | 18,870 | 19,686 |','| Missing published numeric observations | 816 | 0 |','| Incorrect existing numeric observations | 0 | 0 |','| Intentional historical n/a cells | 1,110 | 1,158 |','| Source series across releases | 36 | 36 |','',
 'The original has 19,980 matched slots when its 1,110 n/a cells are included. There are 864 missing country/year/series slots: 816 numeric values and 48 historical n/a slots. The reviewed table has 20,844 slots in total. Numeric comparisons use exact equality at the source precision; no rounding, rescaling or recomputation was applied.','',
 'Missing countries restored: Democratic Republic of the Congo (COD), Republic of the Congo (COG), Federated States of Micronesia (FSM), Republic of Korea (KOR), Saint Lucia (LCA), North Macedonia (MKD), Democratic People’s Republic of Korea (PRK) and Eswatini (SWZ). Reviewed aliases include punctuation variants in the 2023 sheet.','',
 '## Findings and disposition','']
for issue in a['issues']:
    scope=issue['scope'];actual_value=issue['actual'];expected_value=issue['expected'];e=issue['evidence']
    if isinstance(scope,dict):scope=json.dumps(scope,ensure_ascii=False)
    if isinstance(actual_value,(dict,list)):actual_value=json.dumps(actual_value,ensure_ascii=False)
    if isinstance(expected_value,(dict,list)):expected_value=json.dumps(expected_value,ensure_ascii=False)
    if isinstance(e,dict):e=json.dumps(e,ensure_ascii=False)
    lines += [f"### {issue['id']} — {issue['severity']} — {issue['status']}",'',f"Scope: {scope}. Classification: {issue['category']}.",'',f'Original / finding: {actual_value}','',f'Expected / correction: {expected_value}','',f'Evidence: {e}','']
lines += ['## Methodology and framework decisions','',
 'This is a composite index with separate criminality and resilience results. The GOCI root is retained as a necessary structural ancestor; it is not an unused component and has no invented overall data series. All 37 framework components are required, so no components were removed or marked red and none are new/green. Current Comments explicitly records the zero-removal result. Stable project codes are preserved even where publisher ordinal numbers differ.','',
 'All 36 exported series have type=score, min=1 and max=10 in framework. Scores are not duplicated into the raw-unit field. The 32 leaf series are publisher expert-assessment ratings used as flagged score fallbacks because separate raw quantitative series are not supplied in the published Index score dataset. This does not claim that the ratings are counts or that a mathematical normalisation from raw quantities was performed. The four aggregates remain published scores.','',
 'The six series absent in 2021 are CM_11, CM_12, CM_13, CM_14, CM_15 and CA_4. Their 2021 cells remain n/a. All have later-year observations and were not pruned. The root, source coverage, fallback codes and historical limits are explained in refreshed Comments rather than appending to an earlier review.','',
 'The 194 research profiles in the methodology are consistent with the dataset/platform covering 193 UN member states: methodology note 2 explains the additional Kosovo research profile. No external country observations were added. Any applicable saved Kosovo lookup identifiers use XKX.','',
 '## Preservation and verification','',
 '- Source, base, original export and guide hashes are unchanged; SHA-256 values are in audit.json.',
 '- Every source observation was freshly reread after saving, and every saved key/value, type and intentional n/a was reconciled. There are no duplicate, missing, mismatched or extra numeric observations.',
 '- All 37 framework codes, parent chains, within-parent orders, level selectors, score types/bounds and 32 fallback flags were checked. No orphan/cycle or stale unused-component reference remains.',
 '- The native base package was preserved around Artifact Tool-authored edits. All 40 cell annotations, native drawings, custom XML, styles and relationships were retained/restored. Part renumbering in the producer export was not mistaken for annotation loss.',
 '- Unrelated ReadMe, developer, category, breakdown and help content was preserved. The report URL was updated, obsolete broken scaling examples cleared, and the unused country lookup was guarded for blank input. Source values were not rescaled.',
 '- ZIP/XML integrity and every internal relationship target were checked. Sheet element-order and formula checks were run separately. Calculation mode is Automatic except data tables, with iteration enabled (100 iterations, 0.001 maximum change).',
 '- Changed data, framework scale/fallback fields, metadata, levels and Comments were rendered for visual inspection. An in-memory calculation check tested the blank and populated country lookup without altering the delivered file.',
 '- Native Microsoft Excel reopening/recalculation was not performed. Artifact rendering, typed-reader reopening, formula checks and ZIP checks do not prove native Excel application behaviour.',
 '',f"Overlapping base/source numeric differences: {len(base_differences)}. Detailed evidence, if any, is in base-source-differences.json. The supplied current source remains authoritative; input base values were not overwritten.",'',
 '## Producer checks','',
 a['producer_claims_reviewed']['assessment'],'',
 '## Evidence files','',
 '- value-comparison.json: all original-export comparisons, including source cell evidence and omitted observations.',
 '- mapping.json: independent release-specific source-header to stable-code mapping.',
 '- issues.json: complete findings, scopes, severity and status.',
 '- verification.json and package-preservation.json: saved-copy checks and native-feature preservation.',
 '- inspection-independent.json, audit.json and the run scripts: full inspection, hashes, guide rules and reproducible audit/correction evidence.','',
 '## Official references','']
for ref in a['external_sources']:lines.append(f"- {ref['url']} — {ref['use']}")
(RUN/'audit-report.md').write_text('\n'.join(lines)+'\n',encoding='utf-8')
print(json.dumps(check,indent=2));print('REPORT',RUN/'audit-report.md')
