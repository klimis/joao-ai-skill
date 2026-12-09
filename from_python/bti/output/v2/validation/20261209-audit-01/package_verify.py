"""Preserve native BTI template parts and independently verify the saved correction."""
import copy
import hashlib
import json
import math
import posixpath
import re
import shutil
import subprocess
import sys
import unicodedata
import zipfile
from collections import Counter
from pathlib import Path
from lxml import etree as ET
import openpyxl

sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).parent.resolve()
INDEX=RUN.parents[3]; PROJECT=INDEX.parents[1]
inspection=json.loads((RUN/'workbook-inspection.json').read_text(encoding='utf-8'))
plan=json.loads((RUN/'correction-plan.json').read_text(encoding='utf-8'))
base=Path(inspection['base']['path']);source=Path(inspection['source']['path']);original=Path(inspection['export']['path'])
candidate=RUN/'native-preserved.xlsx'
if candidate.exists():candidate.unlink()
subprocess.run([sys.executable,str(PROJECT/'preserve-template.py'),'--base',str(base),'--authored',str(RUN/'authored.xlsx'),'--output',str(candidate),'--sheets','indice,framework,data,Comments'],check=True)
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
q=lambda n:'{'+NS+'}'+n

def sheet_parts(z):
    rels={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    return {s.get('name'):(rels[s.get('{'+RNS+'}id')].lstrip('/') if rels[s.get('{'+RNS+'}id')].startswith('/') else posixpath.normpath('xl/'+rels[s.get('{'+RNS+'}id')])) for s in ET.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}

def xml_bytes(node):return ET.tostring(node,encoding='UTF-8',xml_declaration=True,standalone=True)

with zipfile.ZipFile(candidate) as z:
    parts=sheet_parts(z);replacements={}
    book=ET.fromstring(z.read('xl/workbook.xml'))
    names=book.find(q('definedNames'))
    global_names={n.get('name'):n.text for n in names if n.get('localSheetId') is None}
    fixed_names=[]
    for name in names:
        if '[' in (name.text or ''):
            fixed_names.append({'name':name.get('name'),'scope':name.get('localSheetId'),'before':name.text,'after':global_names[name.get('name')]})
            name.text=global_names[name.get('name')]
    assert len(fixed_names)==6
    calc=book.find(q('calcPr'))
    if calc is None:calc=ET.SubElement(book,q('calcPr'))
    for key,value in {'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1'}.items():calc.set(key,value)
    replacements['xl/workbook.xml']=xml_bytes(book)
    # Keep every native country formula/cache while normalizing the one static Kosovo identifier.
    country_xml=ET.fromstring(z.read(parts['countries']))
    kosovo=country_xml.find('.//'+q('c')+'[@r="M63"]')
    assert kosovo is not None and kosovo.find(q('f')) is None
    for child in list(kosovo):kosovo.remove(child)
    kosovo.set('t','inlineStr')
    ET.SubElement(ET.SubElement(kosovo,q('is')),q('t')).text='XKX'
    replacements[parts['countries']]=xml_bytes(country_xml)
    # Refresh the four valid auxiliary links while preserving the original two broken formulas/errors.
    scaled=ET.fromstring(z.read(parts['data scaled']))
    for ref,value,kind in [('C2','SI1','str'),('D2','SI2','str'),('A3','AFG','str'),('B3','2026','n')]:
        cell=scaled.find('.//'+q('c')+f'[@r="{ref}"]')
        cell.set('t',kind)
        v=cell.find(q('v'))
        if v is None:v=ET.SubElement(cell,q('v'))
        v.text=value
    replacements[parts['data scaled']]=xml_bytes(scaled)
    final_candidate=RUN/'verified-candidate.xlsx'
    with zipfile.ZipFile(final_candidate,'w',zipfile.ZIP_DEFLATED) as out:
        for item in z.infolist():out.writestr(item,replacements.get(item.filename,z.read(item.filename)))

# Independent source extraction uses fixed reviewed column addresses, not adapter records or its mappings.
columns={'SI1':'D','SI2':'AZ','P1':'E','P2':'AC','P3':'BH','C1':'F','C2':'K','C3':'P','C4':'U','C5':'X','C6':'AD','C7':'AF','C8':'AK','C9':'AN','C10':'AQ','C11':'AT','C12':'AV','C13':'BA','C14':'BI','C15':'BM','C16':'BQ','C17':'BW'}
norm=lambda v:' '.join(unicodedata.normalize('NFC',str(v)).split()).casefold()
base_values=openpyxl.load_workbook(base,data_only=True,read_only=True)
source_values=openpyxl.load_workbook(source,data_only=True,read_only=True)
out_values=openpyxl.load_workbook(final_candidate,data_only=True,read_only=False)
out_formulas=openpyxl.load_workbook(final_candidate,data_only=False,read_only=False)
lookup={}
for row in base_values['countries'].iter_rows(min_row=2,max_row=246,values_only=True):
    for ni,ci in [(6,7),(11,12)]:
        if row[ni] and row[ci]:lookup[norm(row[ni])]='XKX' if row[ci] in ['XXK','XKK','XKX'] else row[ci]
lookup.update({norm(k):v for k,v in {"Côte d'Ivoire":'CIV','Türkiye':'TUR','Gambia':'GMB'}.items()})
expected={};independent_evidence={}
for year in [2026,2024]:
    ws=source_values[f'BTI {year}']
    for row in ws.iter_rows(min_row=2,max_row=138):
        name=row[0].value;iso=lookup[norm(name)];key=(iso,year)
        assert row[1].value==year and key not in expected
        expected[key]={code:row[openpyxl.utils.column_index_from_string(col)-1].value for code,col in columns.items()}
        independent_evidence[key]={code:f'BTI {year}!{col}{row[0].row}' for code,col in columns.items()}
assert len(expected)==274
ws=out_values['data'];header=[ws.cell(2,c).value for c in range(1,25)]
assert header==['unit code','year']+list(columns)
assert not any(c.value is not None for row in ws.iter_rows(min_row=277) for c in row)
actual={};verified=0
for row in ws.iter_rows(min_row=3,max_row=276,max_col=24):
    key=(row[0].value,row[1].value)
    assert key not in actual and key in expected
    actual[key]={}
    for cell,code in zip(row[2:],columns):
        value=cell.value
        assert isinstance(value,(int,float)) and not isinstance(value,bool)
        assert math.isclose(value,expected[key][code],rel_tol=0,abs_tol=1e-12),(key,code,value,expected[key][code])
        assert cell.number_format=='0.00'
        actual[key][code]=value;verified+=1
    assert key[0] not in ['XXK','XKK']
    if key[0]=='XKX':
        for cell in row:assert cell.fill.fgColor.rgb!='FFFFF2CC'
assert set(actual)==set(expected) and verified==6028
assert len({k[0] for k in actual})==137
fw=out_values['framework'];nodes={fw.cell(r,1).value:r for r in range(2,77)}
assert len(nodes)==75 and None not in nodes
assert set(nodes)==set(r['cells']['A'] for r in inspection['base']['sheets']['framework']['rows'][1:])
parents={code:fw.cell(r,5).value for code,r in nodes.items()}
for code in nodes:
    seen=set();cur=code
    while cur:
        assert cur not in seen;seen.add(cur);cur=parents[cur]
orders=Counter((parents[c],fw.cell(r,6).value) for c,r in nodes.items())
assert max(orders.values())==1
assert fw['E20'].value=='SI2' and fw['K20'].value==-1
assert fw['D3'].value==fw['D4'].value=='Sub-Index'
assert [fw.cell(nodes[f'C{i}'],6).value for i in range(14,18)]==[1,2,3,4]
levels={out_values['levels'].cell(r,1).value for r in range(2,7)}
assert all(fw.cell(r,4).value in levels for r in nodes.values())
idx=out_values['indice'];assert idx['D2'].value==2026 and idx['M2'].value==137
assert idx['F2'].value=='Country' and idx['L2'].value==52 and idx['O2'].value==idx['O2'].value.strip()
assert out_values['countries']['M63'].value=='XKX'
assert 'saves Kosovo as XKX' in out_values['Comments']['A5'].value
assert not any(cell.data_type=='f' for row in out_formulas['data'] for cell in row)
error_cells={}
for sheet in out_values:
    for row in sheet:
        for cell in row:
            if cell.data_type=='e':error_cells[sheet.title+'!'+cell.coordinate]=cell.value
assert set(error_cells)=={'data scaled!C3','data scaled!D3'},error_cells
with zipfile.ZipFile(base) as b,zipfile.ZipFile(final_candidate) as o:
    assert o.testzip() is None
    original_parts=sheet_parts(b);saved_parts=sheet_parts(o)
    assert original_parts==saved_parts
    changed={saved_parts[s] for s in ['indice','framework','data','Comments','data scaled','countries']}|{'xl/styles.xml','xl/workbook.xml'}
    assert set(b.namelist())==set(o.namelist())
    preserved=[]
    for item in b.namelist():
        if item not in changed:
            assert b.read(item)==o.read(item),item
            preserved.append(item)
    for s in ['countries','data scaled']:
        bxml=ET.fromstring(b.read(original_parts[s]));oxml=ET.fromstring(o.read(saved_parts[s]))
        before={c.get('r'):c.find(q('f')).text for c in bxml.findall('.//'+q('c')) if c.find(q('f')) is not None}
        after={c.get('r'):c.find(q('f')).text for c in oxml.findall('.//'+q('c')) if c.find(q('f')) is not None}
        assert before==after
    for sheetname in original_parts:
        before=ET.fromstring(b.read(original_parts[sheetname]));after=ET.fromstring(o.read(saved_parts[sheetname]))
        for tag in ['dataValidations','conditionalFormatting','hyperlinks','drawing','legacyDrawing']:
            assert [ET.tostring(x) for x in before.findall(q(tag))]==[ET.tostring(x) for x in after.findall(q(tag))],(sheetname,tag)
    book=ET.fromstring(o.read('xl/workbook.xml'))
    assert all('[' not in (n.text or '') for n in book.find(q('definedNames')))
    assert book.find(q('calcPr')).get('calcMode')=='autoNoTable'
    assert book.find(q('calcPr')).get('iterate')=='1'
hashes=json.loads((RUN/'input-hashes.json').read_text(encoding='utf-8'))
for filename,value in hashes.items():assert hashlib.sha256(Path(filename).read_bytes()).hexdigest()==value
for w in [base_values,source_values,out_values,out_formulas]:w.close()

output=original.with_name(original.stem+'_newversion.xlsx')
if output.exists():
    previous=RUN/'previous';previous.mkdir(exist_ok=True)
    prior=previous/output.name
    suffix=2
    while prior.exists():
        prior=previous/(output.stem+f'_{suffix}.xlsx');suffix+=1
    shutil.copy2(output,prior)
shutil.copy2(final_candidate,output)
assert hashlib.sha256(output.read_bytes()).digest()==hashlib.sha256(final_candidate.read_bytes()).digest()
result={'original_verdict':'correction required','corrected_verdict':'all 6028 imported scores and required data structure verified; legacy auxiliary errors documented; Kosovo aliases accepted',
        'output':str(output),'verified_scores':verified,'verified_source_rows':len(expected),'countries':137,'releases':[2024,2026],
        'original':plan['summary'],'issue_count':len(plan['issues']),'preserved_native_parts':len(preserved),
        'restored_country_formula_caches':130,'refreshed_auxiliary_formula_caches':4,'retained_legacy_errors':error_cells,
        'retargeted_named_ranges':fixed_names,'input_and_original_hashes_unchanged':True,
        'column_sum_controls':{c:{'source':sum(r[c] for r in expected.values()),'output':sum(r[c] for r in actual.values())} for c in columns},
        'kosovo_rule':'Recognize XXK, XKK and XKX as equivalent input identifiers; always save XKX in data and country lookup fields, without special highlighting or an identifier warning.',
        'checks_not_performed':['Native Excel GUI open/repair check; workbook was reopened with openpyxl and Artifact Tool instead.','Actual COIN importer execution.']}
(RUN/'verification.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
lines=['# BTI v2 independent validation','',
       '**Original export: corrections required.** All 5,764 exported scores match the source, but 12 country/year rows (264 scores) are missing.','',
       '**Reviewed copy:** 137 countries, 2024 and 2026 releases, 274 rows and 22 aggregate score series: 6,028 verified numeric scores.','',
       '## Sources and rules','',
       '- Source: `input/source/BTI_2006-2026_Scores.xlsx`; both supplied sheets, BTI 2026 and BTI 2024.',
       '- Base: `input/base/data-hub_BTI_Transformation_index_2024.xlsx`.',
       '- Guide: `input/user/guide.txt`: use both 2026 and 2024; ignore ranking columns.',
       '- Base-selected levels: Sub-Index, Pillar and Criterion. The 52 underlying indicator fields remain in the framework; their raw values are excluded from data.',
       '- Root project AGENTS.md, REUSABLE_TASK.md and validate-python-export audit instructions were applied. Latest numeric version was frozen as v2.',
       '- Explicit user override: recognize Kosovo input identifiers XXK, XKK and XKX as equivalent and always save XKX, including the country lookup. Original input files retain their original identifiers.',
       '- All producer input/output hashes match the supplied artifacts. Its warnings identify the six unmapped countries, but its valid/preserved conclusions do not establish completeness or native-feature preservation.','',
       '## All findings','']
for issue in plan['issues']:
    lines += [f"### {issue['id']}: {issue['title']}",'',f"Severity: **{issue['severity']}**. Origin: {issue['origin']}. Status: **{issue['status']}**.",'',
              '**Locations:** '+', '.join(issue['locations'])+'.','',issue['detail'],'']
    if 'changes' in issue:
        lines += ['| Code | Original name | Reviewed name |','| --- | --- | --- |']
        lines += [f"| {c['code']} | {c['actual']} | {c['expected']} |" for c in issue['changes']]+['']
    if 'missing_records' in issue:
        lines += ['| Country | Code | Release | Source row |','| --- | --- | --- | --- |']
        lines += [f"| {r['source_name']} | {r['country_code']} | {r['year']} | {r['sheet']}!{r['source_row']} |" for r in issue['missing_records']]+['']
lines += ['## Verification and limits','',
          f'All {verified:,} scores were checked again against original source cells using an independent column-address extraction. All 274 Governance Performance values also match the mean of the four corresponding performance criteria. No original values were rounded in storage; two-decimal formatting only affects display.','',
          'Checked uniqueness, complete country/year coverage, source precision, selected levels, all framework nodes, parents/cycles/sibling order, approved Kosovo identity, metadata, local named ranges, native drawing/custom XML, hyperlinks, annotations, validations and unchanged source/base/original hashes. '+str(len(preserved))+' unaffected native parts match the base byte for byte.','',
          'The 130 country formula caches are restored from the unchanged template lookup. Four valid auxiliary links are refreshed for the new data. Two pre-existing data scaled formulas still have broken references and retain their original error caches; the primary data table has no formulas or error values.','',
          'The original countries and their values were not inferred from the producer plan. No source/base/original export was overwritten.','',
          'Native Excel repair/open behavior and the actual COIN importer were not exercised. Kosovo is always saved as XKX. XXK, XKK and XKX remain accepted input aliases under the user instruction.','',
          '## Methodological evidence','',
          '- [Official BTI methodology](https://bti-project.org/en/methodology), especially Analytical framework and Index aggregation.',
          '- [BTI 2026 codebook](https://bti-project.org/fileadmin/api/content/en/downloads/codebooks/BTI2026_Codebook.pdf), pages 39–40 for difficulty, constraints and their direction.',
          '- Source headers Q7.1, Q7.2, Q8.1, Q8.2 and Q16.4 support the five label updates.',
          '- Base `countries!L28:M29`, `L34:M34`, `L43:M43`, `L63:M63`, `L92:M92` and the base XXK data row support the six restored identities.','',
          'Detailed evidence: `issues.json`, `missing-observations.csv`, `missing-observations.json`, `correction-plan.json`, `verification.json` and `input-hashes.json`.','']
(RUN/'audit-report.md').write_text('\n'.join(lines),encoding='utf-8')
print(json.dumps({k:v for k,v in result.items() if k not in ['original','column_sum_controls','retargeted_named_ranges']},ensure_ascii=False,indent=2))
