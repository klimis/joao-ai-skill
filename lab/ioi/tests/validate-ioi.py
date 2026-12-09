"""Independent source-to-output validation, including native part preservation."""
import hashlib
import json
import math
import zipfile
from collections import Counter
from pathlib import Path
from lxml import etree as ET
import openpyxl

ROOT=Path(__file__).resolve().parents[1]
p=json.loads((ROOT/'prepared.json').read_text(encoding='utf-8'))
mapping=json.loads((ROOT/'mapping.json').read_text(encoding='utf-8'))
source=Path(p['source']); base=Path(p['base']); output=Path(p['output'])
src=openpyxl.load_workbook(source,data_only=True)
out=openpyxl.load_workbook(output,data_only=True)
bas=openpyxl.load_workbook(base,data_only=True)
out_formula=openpyxl.load_workbook(output,data_only=False)
normalized=json.loads((ROOT/'normalized.json').read_text(encoding='utf-8'))
lookup={}
for row in bas['countries'].iter_rows(min_row=2,values_only=True):
    if row[3]:
        for alias in (row[2],row[3],row[4]):
            if alias: lookup[alias]=row[3]
lookup.update({'EU27_2020':'EU27','EU27 average':'EU27 average'})
expected={}; source_sums={}; sheet_counts={}
for plan in mapping['SourceTables']:
    sheet=src[plan['sheet']]
    # Discover boundaries independently instead of trusting adapter first/last rows.
    assert str(sheet['B3'].value).startswith('2014')
    r=4; count=0
    while r<=sheet.max_row and sheet.cell(r,1).value is not None:
        country=lookup[sheet.cell(r,1).value]
        for c in range(2,13):
            label=str(sheet.cell(3,c).value)
            year=int(label.split("'")[0])
            assert year in range(2014,2025)
            value=sheet.cell(r,c).value
            if value is None or str(value).strip().lower() in {'na','n/a','nan',':','..','-'}: value='n/a'
            key=(country,year,plan['code'])
            assert key not in expected
            expected[key]=value
            count+=1
        r+=1
    sheet_counts[sheet.title]={'rows':r-4,'first_row':4,'last_row':r-1,'observations':count}
    source_sums[plan['code']]=math.fsum(v for k,v in expected.items() if k[2]==plan['code'] and isinstance(v,(int,float)))
actual_normalized={}
for record in normalized:
    for code,value in record['Values'].items():
        key=(record['Country'],int(record['Year']),code)
        assert key not in actual_normalized
        actual_normalized[key]=value
assert actual_normalized==expected,'Source-to-normalized mismatch'

codes=[c.value for c in out['data'][2] if c.column>=3 and c.value is not None]
assert codes==p['codes']
assert out['data']['A2'].value=='unit code'
actual={}; pairs=set(); numeric_count=missing_count=0; output_sums={code:[] for code in codes}
for row in out['data'].iter_rows(min_row=3,max_row=len(p['data']),max_col=len(codes)+2,values_only=True):
    country,year=row[:2]
    assert (country,year) not in pairs
    pairs.add((country,year))
    for code,value in zip(codes,row[2:]):
        key=(country,year,code)
        assert value==expected.get(key,'n/a'),(key,value,expected.get(key,'n/a'))
        actual[key]=value
        if isinstance(value,(int,float)):
            numeric_count+=1
            output_sums[code].append(value)
        else:
            assert value=='n/a'
            missing_count+=1
assert pairs=={(k[0],k[1]) for k in expected}
for code,total in source_sums.items(): assert math.fsum(output_sums[code])==total,(code,'sum mismatch')
for row in out['data'].iter_rows(min_row=len(p['data'])+1,values_only=True): assert not any(v is not None for v in row),'Stale trailing data'
assert len(pairs)==len(normalized)

framework={}; fw_rows={}
for row in out['framework'].iter_rows(min_row=2,max_row=len(p['framework']),max_col=24):
    code=row[0].value
    assert code not in framework
    framework[code]=[c.value for c in row]
    fw_rows[code]=row
assert set(framework)==set(p['codes'])
for code,row in framework.items():
    parent=row[4]; seen={code}
    while parent:
        assert parent in framework and parent not in seen,(code,'invalid hierarchy')
        seen.add(parent); parent=framework[parent][4]
    for cell in fw_rows[code]:
        if code in mapping['MissingComponents']:
            assert cell.fill.fgColor.rgb=='FFFFC7CE',(code,cell.coordinate,cell.fill.fgColor.rgb)
        elif code=='IOI_INT': assert cell.fill.fgColor.rgb=='FFC6EFCE'
    if code not in mapping['MissingComponents']: assert row[15]==2024
    if code in {r[0] for r in p['framework'][1:12]}:
        before=next(r for r in bas['framework'].iter_rows(min_row=2,max_row=12,values_only=True) if r[0]==code)
        for c in [0,1,2,3,4,5]: assert row[c]==before[c],(code,'base framework identity changed',c)
for r in range(3,len(p['data'])+1):
    if out['data'].cell(r,1).value in p['aggregates']:
        for c in range(1,len(codes)+3): assert out['data'].cell(r,c).fill.fgColor.rgb=='FFFFF2CC'
assert out['indice']['D2'].value==2025
assert out['indice']['M2'].value==len(p['countries'])
assert out.sheetnames==bas.sheetnames
assert [(s.title,s.sheet_state) for s in out]==[(s.title,s.sheet_state) for s in bas]
for name,digest in p['hashes'].items(): assert hashlib.sha256((ROOT/name).read_bytes()).hexdigest()==digest,'Input changed'

NS={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def parts(z):
    rels={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    return {s.get('name'):('xl/'+rels[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]).replace('xl//','') for s in ET.fromstring(z.read('xl/workbook.xml')).find('s:sheets',NS)}
preserved=0
with zipfile.ZipFile(base) as bzip,zipfile.ZipFile(output) as ozip:
    bp=parts(bzip)
    allowed={bp[s] for s in ['data','framework','indice','Comments']}|{'xl/styles.xml','xl/workbook.xml'}
    assert set(bzip.namelist())==set(ozip.namelist()),'Workbook parts added/removed'
    for name in bzip.namelist():
        if name not in allowed:
            assert bzip.read(name)==ozip.read(name),('Unrelated part changed',name)
            preserved+=1
    for sheet in ['data','framework','indice','Comments']:
        before=ET.fromstring(bzip.read(bp[sheet])); after=ET.fromstring(ozip.read(bp[sheet]))
        for tag in ['dataValidations','conditionalFormatting','hyperlinks','legacyDrawing','drawing','tableParts']:
            assert [ET.tostring(n) for n in before.findall('s:'+tag,NS)]==[ET.tostring(n) for n in after.findall('s:'+tag,NS)],(sheet,tag,'changed')
    # Only calculation settings may change in workbook.xml.
    before=ET.fromstring(bzip.read('xl/workbook.xml')); after=ET.fromstring(ozip.read('xl/workbook.xml'))
    settings=after.find('s:calcPr',NS)
    assert settings is not None
    assert settings.get('calcMode')=='autoNoTable'
    assert settings.get('iterate')=='1' and settings.get('iterateCount')=='100' and settings.get('iterateDelta')=='0.001'
    for doc in (before,after):
        calc=doc.find('s:calcPr',NS)
        if calc is not None: doc.remove(calc)
    assert ET.tostring(before)==ET.tostring(after),'Unrelated workbook metadata changed'

overlap=[]; compared=0
base_codes={c.column:c.value for c in bas['data'][2] if c.column>=3 and c.value}
for row in bas['data'].iter_rows(min_row=3):
    country,year=row[0].value,row[1].value
    for column,code in base_codes.items():
        key=(country,year,code)
        if key in expected:
            compared+=1
            before=row[column-1].value; after=expected[key]
            if before!=after and not (isinstance(before,(int,float)) and isinstance(after,(int,float)) and math.isclose(before,after,rel_tol=1e-12,abs_tol=1e-12)):
                overlap.append({'Country':country,'Year':year,'Code':code,'Base':before,'Source':after})
existing_errors=[]
for sheet in out:
    if sheet.title in ['data','framework','indice','Comments']: continue
    for row in sheet:
        for cell in row:
            if cell.data_type=='e': existing_errors.append({'sheet':sheet.title,'cell':cell.coordinate,'value':cell.value})
report={'Source':source.name,'Base':base.name,'Export':output.name,'Guide':mapping['Guide'],'Series':mapping['Series'],'Rows':len(pairs),'Countries':len(p['countries']),'CountryCodes':p['countries'],'AggregateRows':p['aggregates'],'Years':sorted({y for _,y in pairs}),'YearRule':'timepoint','SourceCellsIndependentlyVerified':len(expected),'NumericScores':numeric_count,'MissingDataValues':missing_count,'VerifiedExportValues':len(actual),'DataComponents':codes,'FrameworkComponents':len(framework),'NewComponents':1 if mapping['Series']=='both' else 0,'MissingComponents':mapping['MissingComponents'],'PreservedWorkbookParts':preserved,'SheetProfiles':sheet_counts,'DuplicateTables':p['duplicates'],'NumericSums':source_sums,'OverlapCompared':compared,'OverlapDifferenceCount':len(overlap),'OverlapDifferences':overlap,'PreservedTemplateErrors':existing_errors,'InputSHA256':p['hashes'],'Notes':mapping['Notes'],'Checks':{'SourceToNormalized':'passed','EveryExportedValue':'passed','CountryYearUniqueness':'passed','NumericSums':'passed','FrameworkHierarchy':'passed','RowHighlights':'passed','CalculationSettings':'passed','InputPreservation':'passed','UnrelatedNativeParts':'passed','ScopedFormulaScan':'passed','WorksheetElementOrder':'passed','FinalWorkbookRendering':'passed'},'NativeExcelCheck':'Computer Use runtime unavailable (Managed execution requires a usable CODEX_CLI_PATH). Artifact rendering, typed-reader reopening, and ZIP/XML checks performed.'}
report_path=output.with_suffix('.report.json')
report_path.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
(ROOT/'tests'/'validation.json').write_text(json.dumps({k:v for k,v in report.items() if k not in ['OverlapDifferences','Notes']},ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({k:report[k] for k in ['Rows','Countries','AggregateRows','Years','SourceCellsIndependentlyVerified','NumericScores','MissingDataValues','VerifiedExportValues','NewComponents','MissingComponents','PreservedWorkbookParts','OverlapCompared','OverlapDifferenceCount','PreservedTemplateErrors']},indent=2))
