"""Independent original-source and native-package validation for this LPI pair."""
from collections import Counter
from pathlib import Path
import hashlib
import json
import math
import posixpath
import warnings
import zipfile
import openpyxl
from lxml import etree as ET
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')
root=Path(__file__).resolve().parents[1]
p=json.loads((root/'prepared.json').read_text(encoding='utf-8'))
base=openpyxl.load_workbook(p['Base'],data_only=False)
source=openpyxl.load_workbook(p['Source'],data_only=True)
out=openpyxl.load_workbook(p['Output'],data_only=False)
if 'data' in out.sheetnames and 'data scores' not in out.sheetnames:
    # The user-requested cleanup has its own source and native-preservation
    # checks, using the validated original conversion as its baseline.
    import runpy
    runpy.run_path(str(root/'tests'/'validate-cleanup.py'),run_name='__main__')
    raise SystemExit(0)
normalized=json.loads((root/'normalized.json').read_text(encoding='utf-8'))
assert out.sheetnames==base.sheetnames
assert (root/'guide.txt').read_text(encoding='utf-8-sig').strip()=='use only scores tab for data'
assert '2026' in source['Introduction']['B2'].value and 'definitive 2026' in source['Introduction']['D12'].value
# These explicit column identities are independent of the extraction adapter/mapping.
expected_columns={2:('Prosperity Index','LPI'),5:('Development','D4'),6:('Freedom','D5'),7:('Society','D6'),8:('Standard of Living','P13'),9:('Health','P10'),10:('Education','P11'),11:('Civil Peace','P14'),12:('Freedom of Dissent','P15'),13:('Economic Freedom','P16'),14:('Integrity of Families','P17'),15:('Integrity of Communities','P18'),16:('Integrity of Society','P19'),17:('Integrity of State','P20')}
scores=source['scores']; expected={}; source_values=0
assert scores.max_row==162 and scores.max_column==17
countries={r[3] for r in base['countries'].iter_rows(min_row=2,values_only=True) if r[3]}
for row in range(2,163):
    country=scores.cell(row,1).value
    assert country in countries and country not in expected
    assert scores.cell(row,4).value is None
    expected[country]={}
    for column,(label,code) in expected_columns.items():
        assert scores.cell(1,column).value==label
        value=scores.cell(row,column).value
        assert type(value) in (int,float) and math.isfinite(value) and 0<=value<=100
        expected[country][code]=value;source_values+=1
assert len(expected)==161 and source_values==2254
assert len(normalized)==161
for record in normalized:
    assert record['Year']=='2026'
    assert record['Values']==expected[record['Country']]
assert {r['Country'] for r in normalized}==set(expected)
expected_sums={code:math.fsum(v[code] for v in expected.values()) for _,code in expected_columns.values()}
for code,total in expected_sums.items():assert math.isclose(total,p['NumericSums'][code],rel_tol=0,abs_tol=1e-10)

frame=out['framework']; original_frame=base['framework']
rows={frame.cell(r,1).value:r for r in range(2,396)}
assert frame.max_row==395 and len(rows)==394 and None not in rows
old={original_frame.cell(r,1).value:r for r in range(2,385)}
assert len(old)==383 and set(old)<=set(rows)
active=set(code for _,code in expected_columns.values())
new=set(rows)-set(old); missing=set(old)-active
assert new=={'D4','D5','D6',*[f'P{i}' for i in range(13,21)]}
assert len(missing)==380
allowed_active={5,6,10,11,14,16,17}
for code,r in old.items():
    assert rows[code]==r  # Native legacy comments still refer to their original rows.
    for c in range(1,22):
        if code in active and c in allowed_active:continue
        if code in {'D1','D2','D3'} and c==6:
            assert frame.cell(r,c).value==original_frame.cell(r,c).value+3;continue
        assert frame.cell(r,c).value==original_frame.cell(r,c).value,(code,c)
for code,r in rows.items():
    color='FFC7CE' if code in missing else 'C6EFCE' if code in new else None
    if color:
        assert all(frame.cell(r,c).fill.fgColor.rgb[-6:]==color for c in range(1,22)),code
    else:
        assert all(frame.cell(r,c).fill.fgColor.type!='rgb' or frame.cell(r,c).fill.fgColor.rgb[-6:] not in {'FFC7CE','C6EFCE'} for c in range(1,22)),code
    parent=frame.cell(r,5).value
    assert parent is None or parent in rows,(code,parent)
    seen={code}
    while parent:
        assert parent not in seen,(code,'cycle');seen.add(parent)
        parent=frame.cell(rows[parent],5).value
siblings=[]
for code,r in rows.items():
    if frame.cell(r,5).value:siblings.append((frame.cell(r,5).value,frame.cell(r,4).value,frame.cell(r,6).value))
duplicate_sibling_keys={key for key,count in Counter(siblings).items() if count>1}
legacy_siblings=[(original_frame.cell(r,5).value,original_frame.cell(r,4).value,original_frame.cell(r,6).value) for r in old.values() if original_frame.cell(r,5).value]
assert duplicate_sibling_keys=={key for key,count in Counter(legacy_siblings).items() if count>1}
assert duplicate_sibling_keys=={('P3','Element',4)}  # E14/E20 share this order already in the base.
parents={'D4':'LPI','D5':'LPI','D6':'LPI','P13':'D4','P10':'D4','P11':'D4','P14':'D5','P15':'D5','P16':'D5','P17':'D6','P18':'D6','P19':'D6','P20':'D6'}
for code,parent in parents.items():assert frame.cell(rows[code],5).value==parent

levels={r[0]:(r[1],r[2]) for r in base['levels'].iter_rows(min_row=2,values_only=True) if r[0]}
selected={level for level,(_,mark) in levels.items() if mark=='x'}
assert selected=={'Index','Pillar','Element'}
data=out['data scores']
codes=[data.cell(2,c).value for c in range(3,91)]
expected_codes=[code for code,r in sorted(rows.items(),key=lambda item:(levels[frame.cell(item[1],4).value][0],item[1])) if frame.cell(r,4).value in selected]
assert codes==expected_codes and len(codes)==len(set(codes))==88
assert not {'D4','D5','D6'}&set(codes)
numeric=missing_values=0; observed=set(); actual_sums=Counter()
for row,country in enumerate(sorted(expected),3):
    assert data.cell(row,1).value==country and data.cell(row,2).value==2026
    assert (country,2026) not in observed;observed.add((country,2026))
    for column,code in enumerate(codes,3):
        value=data.cell(row,column).value
        wanted=expected[country].get(code,'n/a')
        assert value==wanted,(row,column,country,code,value,wanted)
        if isinstance(value,(int,float)):numeric+=1;actual_sums[code]+=value
        else:assert value=='n/a';missing_values+=1
assert numeric==1771 and missing_values==12397
for code,total in actual_sums.items():assert math.isclose(total,expected_sums[code],rel_tol=0,abs_tol=1e-8)
for row in data.iter_rows(min_row=164):assert all(c.value is None for c in row)
base_years={r[1] for r in base['data scores'].iter_rows(min_row=3,values_only=True) if r[0]}
assert base_years=={2023}
for sheet in ['framework','data scores','indice','Comments']:
    assert not [(c.coordinate,c.value) for row in out[sheet] for c in row if c.data_type in {'e','f'}],sheet
assert out['indice']['D2'].value==2026 and out['indice']['L2'].value==160 and out['indice']['M2'].value==161
assert all(hashlib.sha256(Path(path).read_bytes()).hexdigest()==sha for path,sha in p['Hashes'].items())

S='http://schemas.openxmlformats.org/spreadsheetml/2006/main';Q=lambda tag:'{'+S+'}'+tag
def parts(z):
    workbook=ET.fromstring(z.read('xl/workbook.xml'))
    rels={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    return {s.get('name'):(rels[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')].lstrip('/') if rels[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')].startswith('/') else posixpath.normpath('xl/'+rels[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')])) for s in workbook.find(Q('sheets'))}
with zipfile.ZipFile(p['Base']) as bz,zipfile.ZipFile(p['Output']) as oz:
    bp=parts(bz);op=parts(oz);assert bp==op and set(bz.namelist())==set(oz.namelist())
    allowed={bp[name] for name in ['framework','data scores','indice','Comments']}|{'xl/styles.xml','xl/workbook.xml'}
    unchanged=[name for name in bz.namelist() if name not in allowed]
    assert all(bz.read(name)==oz.read(name) for name in unchanged)
    wb=ET.fromstring(oz.read('xl/workbook.xml'));calc=wb.find(Q('calcPr'))
    assert all(calc.get(k)==v for k,v in {'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001'}.items())
    indicators=next(n for n in wb.find(Q('definedNames')) if n.get('name')=='indicators')
    assert indicators.text=='framework!$A$2:$A$495'
    fw=ET.fromstring(oz.read(bp['framework']))
    oldfw=ET.fromstring(bz.read(bp['framework']))
    dvs=fw.find(Q('dataValidations'));olddvs=oldfw.find(Q('dataValidations'))
    assert len(dvs)==len(olddvs)
    count=0
    for dv,old_dv in zip(dvs,olddvs):
        if old_dv.get('sqref')=='E3:E51 E53:E107':old_dv.set('sqref','E3:E51 E53:E395');count+=1
        assert ET.tostring(dv)==ET.tostring(old_dv)
    assert count==1
    assert ET.tostring(fw.find(Q('extLst')))==ET.tostring(oldfw.find(Q('extLst')))
    assert all(oz.read(bp[name])==bz.read(bp[name]) for name in base.sheetnames if name not in {'framework','data scores','indice','Comments'})

helper_errors=[{'Sheet':sheet.title,'Cell':c.coordinate,'Error':c.value} for sheet in base for row in sheet for c in row if c.data_type=='e']
report={'Output':p['Output'],'Passed':True,'Guide':{'File':'guide.txt','Rule':'use only scores tab for data'},'Countries':161,'Releases':[2026],'SourceSeries':14,'SourceNumericValues':source_values,'ExportedScoreSeries':11,'DataComponentColumns':88,'ExportedNumericScores':numeric,'MissingScoreCells':missing_values,'FrameworkComponents':394,'NewComponents':sorted(new),'AbsentBaseComponents':380,'RetainedIdentityCodes':['LPI','P10','P11'],'DomainScoresExcludedByBaseLevels':['D4','D5','D6'],'IgnoredSourceSheets':[n for n in source.sheetnames if n!='scores'],'IndependentChecks':['All source cells versus normalized records','All 14,168 exported score cells versus original source','Country/year uniqueness and original ISO3 lookup','All framework codes, retained row positions, parents, sibling order, cycle check and 21-field highlighting','Metadata, native validation extension and named-range coverage','Every unrelated native ZIP part byte-for-byte identical','Both input SHA256 hashes unchanged'],'UnchangedNativeParts':len(unchanged),'OverlappingBaseSourceReleases':[],'PreExistingHelperErrorsPreserved':helper_errors,'Notes':p['Mapping']['Notes'],'ExternalEvidence':p['Mapping']['ExternalEvidence'],'ComputerUse':'Unavailable: Managed execution requires a usable CODEX_CLI_PATH. Excel UI verification could not run.'}
report['PreExistingSiblingOrderDuplicatePreserved']={'Parent':'P3','Level':'Element','Order':4,'Codes':['E14','E20']}
report['FinalWorkbookChecks']={'FormulaAndCalculationSettings':'Passed for all four edited sheets','WorksheetOrderAndErrorCache':'Passed for all 14 worksheet parts','VisualReview':'Seven final ranges rendered and reviewed; native Excel UI unavailable'}
(root/'conversion-report.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
(root/'tests'/'validation.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({key:report[key] for key in ['Passed','Countries','Releases','SourceNumericValues','ExportedNumericScores','MissingScoreCells','FrameworkComponents','AbsentBaseComponents','UnchangedNativeParts']},indent=2))
