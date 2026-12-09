"""Independent source extraction, saved-file and template-preservation checks."""
from collections import Counter, defaultdict
from pathlib import Path
import hashlib
import json
import math
import posixpath
import re
import warnings
import zipfile
from lxml import etree as ET
import openpyxl

warnings.filterwarnings('ignore',category=UserWarning,module='openpyxl')
root=Path(__file__).resolve().parents[1]
p=json.loads((root/'prepared.json').read_text(encoding='utf-8'))
mapping=json.loads((root/'mapping.json').read_text(encoding='utf-8'))
source=Path(p['Source']); template=Path(p['Template']); output=Path(p['Output'])
src=openpyxl.load_workbook(source,data_only=True)
base=openpyxl.load_workbook(template,data_only=True)
out=openpyxl.load_workbook(output,data_only=True)
formula=openpyxl.load_workbook(output,data_only=False)
normalized=json.loads((root/'normalized.json').read_text(encoding='utf-8'))
definitions={d['Source']:d for d in mapping['Components']}
country_codes={}
for row in base['countries'].iter_rows(min_row=2,values_only=True):
    if row[3]:
        for alias in (row[2],row[4]):
            if alias: country_codes[alias]=row[3]
country_codes['EU27_2020']='EU27'

# Independent row discovery: numbered fields are excluded; named aggregates are selected.
expected={}; excluded=Counter(); source_countries=set(); source_years=set(); flags=Counter()
for row in src['Database'].iter_rows(min_row=2):
    country=row[0].value; year=row[3].value; number=row[4].value; name=row[5].value
    source_countries.add(country); source_years.add(year)
    if str(number)!='NA':
        excluded['Underlying indicator rows']+=1
        continue
    assert name in definitions and definitions[name]['Level'] in {'Index','Pillar','Component'}
    assert row[2].value=='eu'
    key=(country_codes[country],year,definitions[name]['Code'])
    assert key not in expected
    value=row[6].value
    assert isinstance(value,(int,float)) and not isinstance(value,bool) and math.isfinite(value) and 0<=value<=1
    expected[key]=value
    flags[str(row[12].value)]+=1
assert len(expected)==2856
assert source_years==set(range(2020,2026))
assert len(source_countries)==37 and sum(excluded.values())==6414
normal={(r['Country'],int(r['Year']),c):v for r in normalized for c,v in r['Values'].items()}
assert normal==expected,'Source-to-normalized mismatch'

codes=[out['data'].cell(2,c).value for c in range(3,20)]
assert codes==p['DataCodes'] and len(codes)==17
actual={}; pairs=set(); sums=defaultdict(list); zeros=0
for r in range(3,171):
    country=out['data'].cell(r,1).value; year=out['data'].cell(r,2).value
    assert (country,year) not in pairs
    pairs.add((country,year))
    for c,code in enumerate(codes,3):
        key=(country,year,code); cell=out['data'].cell(r,c)
        assert cell.data_type=='n' and cell.value==expected[key],(key,cell.value,expected[key])
        actual[key]=cell.value; sums[code].append(cell.value); zeros+=cell.value==0
    if country=='EU27':
        assert all(out['data'].cell(r,c).fill.fgColor.rgb=='FFFFF2CC' for c in range(1,20))
assert actual==expected and len(pairs)==168
assert {k[0] for k in pairs}==set(p['Countries'])|{'EU27'}
assert all(out['data'].cell(2,c).value is None for c in range(20,out['data'].max_column+1))
for code,values in sums.items(): assert math.fsum(values)==p['NumericSums'][code],('sum mismatch',code)
for row in out['data'].iter_rows(min_row=171,values_only=True): assert not any(v is not None for v in row),'Stale trailing data'

framework={}; counts=Counter()
for row in out['framework'].iter_rows(min_row=2,max_row=54,max_col=24):
    code=row[0].value; assert code not in framework
    framework[code]=[c.value for c in row]; counts[row[3].value]+=1
    assert all(c.fill.fgColor.rgb=='FFC6EFCE' for c in row),(code,'green fill')
assert counts=={'Index':1,'Pillar':4,'Component':12,'Indicator':36}
assert framework['STSCI'][1]=='Startup and scaleup index'
assert framework['STSCI_I15'][4]=='STSCI_2_3','Indicator 15 belongs to Public sector expenditure'
assert framework['STSCI_I14'][4]=='STSCI_2_2','Indicator 14 belongs to Business R&D expenditure'
independent_membership={'STSCI_1_1':range(1,4),'STSCI_1_2':range(4,7),'STSCI_1_3':range(7,10),'STSCI_2_1':range(10,14),'STSCI_2_2':[14],'STSCI_2_3':range(15,19),'STSCI_3_1':range(19,22),'STSCI_3_2':range(22,24),'STSCI_3_3':range(24,28),'STSCI_4_1':range(28,33),'STSCI_4_2':range(33,36),'STSCI_4_3':[36]}
for parent,numbers in independent_membership.items():
    assert {code for code,row in framework.items() if row[4]==parent}=={f'STSCI_I{n:02}' for n in numbers},('Published indicator membership',parent)
sibling_orders=defaultdict(list)
for code,row in framework.items(): sibling_orders[row[4]].append(row[5])
for parent,orders in sibling_orders.items(): assert sorted(orders)==list(range(1,len(orders)+1)),('Sibling order',parent,orders)
source_indicator_labels={}
for r in src['Database'].iter_rows(min_row=2,values_only=True):
    if r[2]=='eu' and isinstance(r[4],int): source_indicator_labels[r[4]]=r[5]
for n,label in source_indicator_labels.items(): assert framework[f'STSCI_I{n:02}'][1]==label,('Indicator label mismatch',n)
for code,row in framework.items():
    parent=row[4]; seen={code}
    while parent:
        assert parent in framework and parent not in seen,(code,'bad hierarchy')
        seen.add(parent); parent=framework[parent][4]
    assert row[15]==2025 and row[16]=='score' and row[18:20]==[0,1]
for row in out['framework'].iter_rows(min_row=55,values_only=True): assert not any(v is not None for v in row),'Template framework demo remains'
assert set(codes)=={code for code,row in framework.items() if row[3] in {'Index','Pillar','Component'}}
selected={r[0] for r in out['levels'].iter_rows(min_row=2,values_only=True) if r[2]=='x'}
assert selected=={'Index','Pillar','Component'}
assert out['indice']['A2'].value=='STSCI'
assert out['indice']['B2'].value=='Startup and scaleup index'
assert out['indice']['C2'].value==2026 and out['indice']['D2'].value==2026
assert out['indice']['L2'].value==36 and out['indice']['M2'].value==27
assert out['indice']['N2'].value=='Index' and out['indice']['O2'].value=='EISMEA-EU-ECOSYSTEMS@ec.europa.eu'
assert out['categories']['C2'].value=='STSCI'
assert {str(r[0]) for r in out['categories'].iter_rows(min_row=3,values_only=True) if r[2]=='x'}=={'20','21','30','T6','T15'}
for row in out['breakdowns'].iter_rows(min_row=2,values_only=True): assert not any(v is not None for v in row),'Example breakdown remains'
for row in out['data scaled'].iter_rows(min_row=3,values_only=True): assert not any(v is not None for v in row),'Example scaled data remains'
for row in formula['data scaled']:
    for c in row: assert c.data_type!='f','Example scaling formula remains'
assert out.sheetnames==base.sheetnames
assert [(s.title,s.sheet_state) for s in out]==[(s.title,s.sheet_state) for s in base]
for filename,digest in p['SHA256'].items(): assert hashlib.sha256(Path(filename).read_bytes()).hexdigest()==digest,'Input modified'

S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R='http://schemas.openxmlformats.org/package/2006/relationships'
q=lambda n:'{'+S+'}'+n
def parts(z):
    rels={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    return {s.get('name'):(rels[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')].lstrip('/') if rels[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')].startswith('/') else posixpath.normpath('xl/'+rels[s.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')])) for s in ET.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}
preserved=0
cleanup=json.loads((root/'tests'/'template-cleanup.json').read_text(encoding='utf-8'))
with zipfile.ZipFile(template) as bzip,zipfile.ZipFile(output) as ozip:
    assert ozip.testzip() is None
    bp=parts(bzip)
    allowed={bp[name] for name in p['Sheets']}|{'xl/styles.xml','xl/workbook.xml','xl/_rels/workbook.xml.rels','[Content_Types].xml'}
    removed=set(bzip.namelist())-set(ozip.namelist())
    assert removed==set(cleanup['RemovedParts'])
    assert not(set(ozip.namelist())-set(bzip.namelist()))
    for name in bzip.namelist():
        if name not in allowed and name not in removed:
            assert bzip.read(name)==ozip.read(name),('Unrelated part changed',name)
            preserved+=1
    for name in p['Sheets']:
        before=ET.fromstring(bzip.read(bp[name])); after=ET.fromstring(ozip.read(bp[name]))
        for tag in ['dataValidations','conditionalFormatting','hyperlinks','legacyDrawing','drawing','tableParts','extLst']:
            assert [ET.tostring(n) for n in before.findall(q(tag))]==[ET.tostring(n) for n in after.findall(q(tag))],(name,tag,'changed')
    wb=ET.fromstring(ozip.read('xl/workbook.xml'))
    calc=wb.find(q('calcPr'))
    assert calc.get('calcMode')=='autoNoTable' and calc.get('iterate')=='1' and calc.get('iterateCount')=='100' and calc.get('iterateDelta')=='0.001'
    assert wb.find(q('externalReferences')) is None
    for name in wb.find(q('definedNames')):
        assert '#REF!' not in (name.text or '') and not re.search(r'\[\d+\]',name.text or '')
    names={n.get('name'):n.text for n in wb.find(q('definedNames')) if n.get('localSheetId') is None}
    assert names['indicators']=='framework!$A$2:$A$495' and names['levels']=='levels!$A$2:$A$108'
    # Native internal relationships must resolve after deleting unused external-link parts.
    for name in ozip.namelist():
        if not name.endswith('.rels'): continue
        owner_dir=posixpath.dirname(posixpath.dirname(name))
        for rel in ET.fromstring(ozip.read(name)):
            if rel.get('TargetMode')=='External': continue
            target=rel.get('Target','')
            full=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(owner_dir,target))
            assert full in ozip.namelist(),('Missing relationship target',name,target,full)

errors=[]; retained_errors=[]
for sheet in out:
    for row in sheet:
        for c in row:
            if c.data_type=='e':
                record={'Sheet':sheet.title,'Cell':c.coordinate,'Error':c.value}
                (errors if sheet.title in p['Sheets'] else retained_errors).append(record)
assert not errors,errors
report={'Source':source.name,'StructureTemplate':'../template.xlsx','Output':output.name,'FirstVersion':True,'DisplayName':'Startup and scaleup index','IndexCode':'STSCI','GuideUsed':None,'YearRule':'Use source Year after published reference-year alignment','Years':sorted(source_years),'Rows':len(pairs),'Countries':len(p['Countries']),'CountryCodes':p['Countries'],'Aggregate':'EU27 (source EU27_2020)','DataComponents':codes,'FrameworkComponents':len(framework),'FrameworkLevelCounts':dict(counts),'NewComponents':53,'MissingComponents':0,'SourceCellsIndependentlyVerified':len(expected),'ExportedScoresVerified':len(actual),'NumericScores':len(actual),'MissingScores':0,'ZeroScoresPreserved':zeros,'NumericSums':{k:math.fsum(v) for k,v in sums.items()},'ExcludedSourceRows':dict(excluded),'UnrelatedPartsPreserved':preserved,'TemplateCleanup':cleanup,'InputSHA256':p['SHA256'],'SourceReview':p['SourceReview'],'RetainedHelperErrors':retained_errors,'Checks':{'SourceToNormalized':'passed','EverySavedScore':'passed','NumericSums':'passed','CountryYearUniqueness':'passed','Hierarchy':'passed','LevelSelection':'passed','Highlighting':'passed','InputPreservation':'passed','NativeFeaturePreservation':'passed','InternalRelationships':'passed','ExternalLinkCleanup':'passed','CalculationSettings':'passed','ExampleRemoval':'passed','AuthoredErrors':'none'},'Notes':mapping['Notes'],'NativeExcelCheck':'Computer Use was not performed: the last Computer tool request was rejected. Typed-reader, XML and rendering checks were used.'}
report.update({'ReportingLimits':['Only normalized aggregate Value scores are included. Underlying raw and normalized indicator values, alternative EU-relative scores, ranks, flags and numerator values are excluded under the index-only template rules.','The source flags post-cutoff scaleup-estimate revisions; published scores are retained.','The existing countries!M2 helper has a cached #N/A error in the original template; it is unrelated to the imported data and is preserved.']})
output.with_suffix('.report.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
(root/'tests'/'validation.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({k:report[k] for k in ['Rows','Countries','Years','FrameworkLevelCounts','NewComponents','ExportedScoresVerified','MissingScores','ZeroScoresPreserved','UnrelatedPartsPreserved','RetainedHelperErrors']},indent=2))
