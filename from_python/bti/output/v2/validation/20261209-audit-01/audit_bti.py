"""Independent BTI source extraction, original-export audit and correction plan."""
import csv
import hashlib
import json
import math
import re
import unicodedata
from collections import Counter
from pathlib import Path
import sys
import openpyxl

sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).parent
d=json.loads((RUN/'workbook-inspection.json').read_text(encoding='utf-8'))
normalize=lambda x:' '.join(unicodedata.normalize('NFC',str(x)).split()).casefold()
saved_country_code=lambda code:'XKX' if str(code).upper() in {'XXK','XKK','XKX'} else code
base=d['base']['sheets'];export=d['export']['sheets']
framework={r['cells']['A']:r for r in base['framework']['rows'][1:]}
codes=['SI1','SI2','P1','P2','P3']+[f'C{i}' for i in range(1,18)]
country={};alias_evidence={}
for r in base['countries']['rows'][1:]:
    c=r['cells']
    for label,iso,col in [(c.get('G'),c.get('H'),'G:H'),(c.get('L'),c.get('M'),'L:M')]:
        if label and iso:
            iso=saved_country_code(iso)
            key=normalize(label)
            if key in country: assert country[key]==iso,(label,country[key],iso)
            country[key]=iso
            alias_evidence[key]=f"base countries!{col}, row {r['row']}"
# Resolve explicit modern-name/Unicode aliases using the base's supported code records.
reviewed_aliases={'Eswatini':'SWZ','North Macedonia':'MKD',"Côte d'Ivoire":'CIV','Gambia':'GMB','Türkiye':'TUR'}
known_codes=set(country.values())
for label,iso in reviewed_aliases.items():
    assert iso in known_codes,(label,iso)
    if normalize(label) not in country:
        country[normalize(label)]=iso
        alias_evidence[normalize(label)]=f'Reviewed modern-name/punctuation alias to base country code {iso}'
source_to_base={'S':'SI1','G':'SI2','SI':'P1','SII':'P2','GII':'P3'}
for i in range(1,18):source_to_base[f'Q{i}']=f'C{i}'
for code,r in framework.items():
    c=r['cells']
    if c['D']=='Indicator':source_to_base[f"Q{c['E'][1:]}.{c['F']}"]=code
assert len(source_to_base)==74
expected={};evidence={};mapping=[];country_rows={};source_names={}
for sheet in ['BTI 2026','BTI 2024']:
    rows=d['source']['sheets'][sheet]['rows'];header=rows[0]['cells'];columns={};all_mapped=[]
    for col,name in header.items():
        if col in ['A','B'] or 'ranking' in normalize(name):continue
        published,label=[p.strip() for p in name.split('|',1)]
        assert published in source_to_base,(sheet,published)
        code=source_to_base[published];all_mapped.append(code);source_names[code]=label
        mapping.append({'sheet':sheet,'column':col,'source_id':published,'source_name':label,'code':code,'base_name':framework[code]['cells']['B'],'evidence':f'{sheet}!{col}1; base framework row {framework[code]["row"]}; published question ID and parent/sibling position'})
        if code in codes:columns[col]=code
    assert len(set(all_mapped))==74
    assert set(columns.values())==set(codes)
    assert len(rows[1:])==137
    for row in rows[1:]:
        c=row['cells'];iso=country[normalize(c['A'])];year=c['B'];key=f'{iso}|{year}'
        assert key not in expected,key
        assert year==int(sheet[-4:])
        expected[key]={};country_rows[key]={'source_name':c['A'],'source_row':row['row'],'sheet':sheet,'country_code':iso,'year':year,'country_evidence':alias_evidence[normalize(c['A'])]}
        for col,code in columns.items():
            value=c.get(col,'n/a')
            assert isinstance(value,(int,float)) and not isinstance(value,bool),(sheet,row['row'],col,value)
            expected[key][code]=value
            evidence[key+'|'+code]=f"{sheet}!{col}{row['row']}"
assert len(expected)==274
assert all(math.isclose(v['P3'],sum(v[f'C{i}'] for i in range(14,18))/4,rel_tol=0,abs_tol=1e-12) for v in expected.values())
actual={};actual_cells={};header=export['data']['rows'][1]['cells']
data_cols={col:code for col,code in header.items() if col not in ['A','B']}
duplicates=[]
for row in export['data']['rows'][2:]:
    c=row['cells'];key=f"{saved_country_code(c['A'])}|{c['B']}"
    if key in actual:duplicates.append(key)
    actual[key]={code:c.get(col,'n/a') for col,code in data_cols.items()}
    actual_cells[key]={code:f'data!{col}{row["row"]}' for col,code in data_cols.items()}
missing_keys=sorted(set(expected)-set(actual));extra_keys=sorted(set(actual)-set(expected))
mismatches=[];matched=0
for key in set(actual)&set(expected):
    for code in codes:
        a=actual[key].get(code);e=expected[key][code]
        if isinstance(a,(int,float)) and not isinstance(a,bool) and math.isclose(a,e,rel_tol=0,abs_tol=1e-12):matched+=1
        else:mismatches.append({'key':key,'code':code,'actual':a,'expected':e,'output_cell':actual_cells[key].get(code),'source_cell':evidence[key+'|'+code]})
issues=[]
def issue(id,severity,origin,title,locations,detail,status='fixed',**extra):
    issues.append({'id':id,'severity':severity,'origin':origin,'title':title,'locations':locations,'detail':detail,'status':status,**extra})
issue('BTI-001','error','converter','Six countries omitted in both releases',['data'],f'{len(missing_keys)} missing country/year rows and {len(missing_keys)*22} missing scores. Resolve aliases; recognize Kosovo input codes XXK, XKK and XKX, and save Kosovo as XKX by user instruction.',missing_records=[country_rows[k] for k in missing_keys])
issue('BTI-002','error','converter','Entity count changed to incomplete coverage',['indice!M2'],'Actual 131; expected 137 countries, as present in both source sheets and the base metadata.',actual=131,expected=137)
issue('BTI-003','error','inherited base','Sub-index level names do not exactly match the levels vocabulary',['framework!D3:D4'],'Actual Sub-index; the selected level in levels!A3 is Sub-Index. Align the two node labels with the template vocabulary.')
issue('BTI-004','error','inherited base','Level of Difficulty is under Governance Performance',['framework!E20','framework!F7','framework!F21:F24'],'C13 belongs to Governance Index (SI2), separately from Governance Performance (P3). Reparent C13 to SI2 and update sibling ordering. Official methodology describes performance weighted by difficulty.')
issue('BTI-005','error','inherited base','Level of Difficulty has the wrong direction',['framework!K20'],'Actual +1 (higher is better); difficulty represents greater constraints, so use -1. Source scores remain unchanged.')
renames={code:source_names[code] for code in ['I20','I21','I24','I25','I48']}
issue('BTI-006','warning','inherited base','Five indicator names retain older terminology',[f'framework!B{framework[c]["row"]}' for c in renames],'Use the current source labels on the same supported question identities; preserve stable codes and existing descriptions.',changes=[{'code':c,'actual':framework[c]['cells']['B'],'expected':n} for c,n in renames.items()])
issue('BTI-007','warning','inherited base','Two governance descriptions are stale or misleading',['framework!C20','framework!C7'],'C13 refers to BTI 2018; P3 describes difficulty adjustment rather than unadjusted governance performance. Replace with release-neutral descriptions supported by the current methodology. All 274 source P3 values equal the mean of C14-C17, excluding C13.')
issue('BTI-008','warning','converter','Formula cached results were discarded',['countries!M2:M131','data scaled!C2:D3','data scaled!A3:B3'],'The original base contains cached results for 136 formula cells. The export retains formulas but has no cached results, so data-only readers see blanks. Restore the native base parts for unaffected supporting sheets; inherited broken scaling formulas remain reported separately.')
issue('BTI-009','warning','converter','A native template drawing and custom XML metadata were lost',['xl/drawings/drawing1.xml','customXml/'],'Restore native template parts/relationships from the base. Changed ZIP part names for comments/shared strings are not themselves errors; verify actual objects and annotations separately.')
issue('BTI-010','warning','inherited base','Legacy scaling formulas contain broken references',['data scaled!C3:D3'],"These formulas reference the nonexistent data scores sheet and #ref! ranges. They are outside the imported data table; preserve them unchanged and flag them, rather than fabricating a scaling model.",status='unresolved (legacy auxiliary sheet; not used by imported data)')
issue('BTI-011','informational','explicit user instruction','Recognize all Kosovo aliases and always save XKX',['data (XKX, 2024 and 2026)','countries!M63','Comments'],'The user approved XXK, XKK and XKX as equivalent input identifiers and requires XKX in saved exports. Both restored data rows and the output country lookup use XKX without an identifier warning or special highlighting; input files retain their original codes.',status='applied (not an input error)')
issue('BTI-012','error','inherited base','Entity type does not match the template list',['indice!F2'],'Actual Countries; the Entities dropdown permits Country. Use the supported exact template value Country.')
issue('BTI-013','warning','inherited base','Primary contact email has trailing whitespace',['indice!O2'],'Trim the two trailing spaces; preserve the contact address itself.')
issue('BTI-014','warning','inherited base','Six scoped named ranges reference old external workbooks',['workbook definedNames'],'Retarget the six scoped Entities/levels/Periodicity/Type definitions to their existing local lookup ranges, preserving their names and sheet scopes.')
issue('BTI-015','warning','inherited base','Long decimal scores and one wrapped description are visually clipped',['data!C3:X264','framework!C48'],'Display scores to two decimals while preserving full stored numeric precision. Fit framework row 48 to its existing wrapped description; retain the text and column widths.')
# Record all detailed missing value instances for a complete issue/evidence export.
details=[{'issue':'BTI-001','key':k,'country':country_rows[k]['source_name'],'code':c,'expected':expected[k][c],'source_cell':evidence[k+'|'+c]} for k in missing_keys for c in codes]
(RUN/'missing-observations.json').write_text(json.dumps(details,ensure_ascii=False,indent=2),encoding='utf-8')
(RUN/'issues.json').write_text(json.dumps(issues,ensure_ascii=False,indent=2),encoding='utf-8')
with (RUN/'missing-observations.csv').open('w',encoding='utf-8-sig',newline='') as f:
    writer=csv.DictWriter(f,fieldnames=list(details[0]));writer.writeheader();writer.writerows(details)
changes=[]
def change(sheet,cell,value):changes.append({'sheet':sheet,'cell':cell,'value':value})
change('indice','M2',137)
change('indice','F2','Country')
change('indice','O2',export['indice']['rows'][1]['cells']['O'].strip())
for code in ['SI1','SI2']:change('framework',f'D{framework[code]["row"]}','Sub-Index')
change('framework','E20','SI2');change('framework','F7',2)
for i in range(14,18):change('framework',f'F{framework[f"C{i}"]["row"]}',i-13)
change('framework','K20',-1)
for code,name in renames.items():change('framework',f'B{framework[code]["row"]}',name)
change('framework','C20','The level of difficulty measures structural constraints on governance using three qualitative indicators and three quantitative indicators (rescaled national income, education and the BTI stateness/rule-of-law scores). It weights governance performance when calculating the Governance Index. Higher scores indicate greater constraints.')
change('framework','C7','Governance performance is the arithmetic mean of Steering Capability, Resource Efficiency, Consensus-Building and International Cooperation. The separate Level of Difficulty is used to adjust this performance when calculating the Governance Index.')
records=[{'country':k.split('|')[0],'year':int(k.split('|')[1]),'values':expected[k]} for k in sorted(expected,key=lambda k:(k.split('|')[0],-int(k.split('|')[1])))]
summary={'version':'v2','countries_expected':137,'countries_exported':len({k.split('|')[0] for k in actual}),'releases':[2024,2026],'selected_series':22,'framework_nodes':75,'source_score_fields_including_raw_indicators':74,'expected_country_year_rows':274,'exported_country_year_rows':len(actual),'missing_country_year_rows':len(missing_keys),'expected_scores':6028,'exported_scores':sum(len(v) for v in actual.values()),'matched_existing_scores':matched,'mismatched_existing_scores':len(mismatches),'missing_scores':len(details),'extra_rows':extra_keys,'duplicate_rows':duplicates,'missing_countries':[country_rows[k]['source_name'] for k in missing_keys if k.endswith('|2026')]}
payload={'summary':summary,'changes':changes,'records':records,'codes':codes,'issues':issues,'mapping':mapping,'country_rows':country_rows,'source_evidence':evidence,'mismatches':mismatches,'source_methodology':['https://bti-project.org/en/methodology','https://bti-project.org/fileadmin/api/content/en/downloads/codebooks/BTI2026_Codebook.pdf']}
(RUN/'correction-plan.json').write_text(json.dumps(payload,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(summary,ensure_ascii=False,indent=2))
print('COUNTRY EXCEPTIONS',[(k,v) for k,v in country_rows.items() if v['source_name'] in ['Kosovo','Eswatini','North Macedonia','Congo, DR','Congo, Rep.','Czechia']][:12])
print('NATIVE FORMULA CACHE COVERAGE')
for name in ['countries','data scaled']:
    f=base[name]['formulas'];bv={str(r['row']):r['cells'] for r in base[name]['rows']};ev={str(r['row']):r['cells'] for r in export[name]['rows']}
    print(name,len(f),sum(bv.get(re.sub(r'\D','',cell),{}).get(re.sub(r'\d','',cell)) is not None for cell in f),sum(ev.get(re.sub(r'\D','',cell),{}).get(re.sub(r'\d','',cell)) is not None for cell in f))
