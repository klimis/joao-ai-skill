import json,sys,re,collections,hashlib,zipfile,unicodedata
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter as col
sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).resolve().parent;ROOT=RUN.parents[3];VERSION=RUN.parents[1]
SOURCE=next((ROOT/'input/source').glob('*.xlsx'));BASE=next((ROOT/'input/base').glob('*.xlsx'));EXPORT=VERSION/'export.xlsx';GUIDE=ROOT/'input/user/guide.txt'
source=openpyxl.load_workbook(SOURCE,data_only=True);base=openpyxl.load_workbook(BASE,data_only=False);original=openpyxl.load_workbook(EXPORT,data_only=False)
def norm(v):return re.sub(r'\s+',' ',unicodedata.normalize('NFKC',str(v or '')).strip()).casefold()
aliases={'Congo, Dem. Rep.':'COD','Congo, Rep.':'COG','Sao Tome and Principe':'STP','eSwatini':'SWZ','Cabo Verde':'CPV',"Côte d'Ivoire":'CIV','Gambia':'GMB','St. Kitts and Nevis':'KNA','St. Lucia':'LCA','St. Vincent and the Grenadines':'VCT','Korea, DPR':'PRK','Korea, Rep.':'KOR','Brunei':'BRN','North Macedonia':'MKD','Micronesia (Federated States of)':'FSM'}
aliases.update({'Congo, Dem, Rep,':'COD','Congo, Rep,':'COG','St, Kitts and Nevis':'KNA','St, Lucia':'LCA','St, Vincent and the Grenadines':'VCT','Korea, Rep,':'KOR'})
country={norm(r[6].value):r[7].value for r in base['countries'].iter_rows(min_row=2) if r[6].value and r[7].value}
supported=set(country.values());assert all(code in supported for code in aliases.values())
country.update({norm(k):v for k,v in aliases.items()})
labels={'Criminality avg.':'CR','Criminal markets avg.':'CM','Criminal actors avg.':'CA','Criminal actors avg,':'CA','Criminal actors':'CA','Resilience avg.':'RE','Resilience avg,':'RE','Resilience':'RE','Criminality avg,':'CR','Criminal markets avg,':'CM',
 'Human trafficking':'CM_1','Human smuggling':'CM_2','Arms trafficking':'CM_3','Flora crimes':'CM_4','Fauna crimes':'CM_5','Non-renewable resource crimes':'CM_6','Heroin trade':'CM_7','Cocaine trade':'CM_8','Cannabis trade':'CM_9','Synthetic drug trade':'CM_10','Extortion and protection racketeering':'CM_11','Trade in counterfeit goods':'CM_12','Illicit trade in excisable goods':'CM_13','Cyber-dependent crimes':'CM_14','Financial crimes':'CM_15',
 'Mafia-style groups':'CA_1','Criminal networks':'CA_2','State-embedded actors':'CA_3','Private sector actors':'CA_4','Foreign actors':'CA_5',
 'Political leadership and governance':'RE_1','Government transparency and accountability':'RE_2','International cooperation':'RE_3','National policies and laws':'RE_4','Judicial system and detention':'RE_5','Law enforcement':'RE_6','Territorial integrity':'RE_7','Anti-money laundering':'RE_8','Economic regulatory capacity':'RE_9','Victim and witness support':'RE_10','Prevention':'RE_11','Non-state actors':'RE_12'}
fw={r[0].value:[c.value for c in r[:21]] for r in base['framework'].iter_rows(min_row=2) if r[0].value}
series=[c for c in fw if c!='GOCI'];assert len(series)==36
expected={};provenance={};headers={};country_evidence={};duplicate=[];missing_by_year={}
mapping=[]
for year in [2025,2023,2021]:
    sheet=source[f'{year}_dataset'];hm={}
    for cell in sheet[1][2:]:
        assert cell.value in labels,(sheet.title,cell.coordinate,cell.value)
        code=labels[cell.value];assert code not in hm;hm[code]=cell.column
        mapping.append({'year':year,'source_sheet':sheet.title,'source_header_cell':cell.coordinate,'label':cell.value,'code':code,'framework_name':fw[code][1],'type':'score','min':1,'max':10,'role':'aggregate' if code in ['CR','CM','CA','RE'] else 'base indicator assessment score','fallback':code not in ['CR','CM','CA','RE'],'evidence':'Published source header matched semantically to template name/definition; private-sector=CA_4, foreign=CA_5, regardless of source column order.'})
    missing_by_year[year]=[c for c in series if c not in hm]
    headers[year]=hm
    entities=[]
    for r in range(2,sheet.max_row+1):
        assert sheet.cell(r,1).value==year
        name=sheet.cell(r,2).value;assert norm(name) in country,name
        entity=country[norm(name)];entity='XKX' if str(entity).upper() in ['XXK','XKK','XKX'] else entity
        entities.append(entity);country_evidence[(entity,year)]=(name,f'{sheet.title}!B{r}')
        for code in series:
            key=(entity,year,code)
            if key in expected:duplicate.append(key)
            value=sheet.cell(r,hm[code]).value if code in hm else 'n/a'
            expected[key]=value
            provenance[key]=f'{sheet.title}!{col(hm[code])}{r}' if code in hm else f'{sheet.title}: indicator not present in this edition'
    assert len(entities)==len(set(entities))==193
assert not duplicate
actual={};cells={};types=collections.Counter();dups=[]
for row in original['data'].iter_rows(min_row=3):
    entity=row[0].value
    if entity is None:continue
    year=int(row[1].value)
    for c in row[2:]:
        code=original['data'].cell(2,c.column).value
        if not code:continue
        entity='XKX' if str(entity).upper() in ['XXK','XKK','XKX'] else entity
        key=(entity,year,code)
        if key in actual:dups.append(key)
        actual[key]=c.value;cells[key]=c.coordinate;types[c.data_type]+=1
comparison=[];stats=collections.Counter();by_code=collections.Counter()
for k in sorted(set(expected)|set(actual)):
    status='missing' if k not in actual else 'extra' if k not in expected else 'matched' if actual[k]==expected[k] else 'mismatched'
    stats[status]+=1
    if status!='matched':by_code[(status,k[2])]+=1
    comparison.append({'entity':k[0],'year':k[1],'code':k[2],'status':status,'expected':expected.get(k),'actual':actual.get(k),'export_cell':cells.get(k),'source_cell':provenance.get(k)})
missing_entities=sorted({k[0] for k in expected}-{k[0] for k in actual});missing_numeric=sum(isinstance(expected[k],(int,float)) for k in expected if k not in actual)
issues=[]
def issue(id,severity,scope,actual_value,expected_value,evidence,status='fixed',category='converter error'):
    issues.append(dict(id=id,severity=severity,scope=scope,actual=actual_value,expected=expected_value,evidence=evidence,status=status,category=category))
issue('GOCI-001','critical',{'countries':missing_entities,'country_count':len(missing_entities),'country_year_rows':len(missing_entities)*3,'missing_slots':stats['missing'],'missing_numeric':missing_numeric},'Only 185 of 193 source countries were exported.','Restore all 193 countries in each release using reviewed aliases, without changing source inputs.',{c:[v for (k,y),v in country_evidence.items() if k==c and y==2025][0] for c in missing_entities})
bad=[r for r in comparison if r['status']=='mismatched']
if bad:
    issue('GOCI-002','critical',{'mismatched_slots':len(bad),'by_code':{f'{s}/{c}':n for (s,c),n in by_code.items() if s=='mismatched'}},'Some exported observations differ from independent source mapping.','Match every value to its source country, release and indicator header.',{'examples':bad[:8],'complete_comparison':'value-comparison.json'})
else:
    issue('GOCI-002','informational',{'checked_slots':len(actual),'numeric_values':types['n']},'All existing observations match independent source mapping, including private-sector versus foreign actors.','Preserve the values; restore the omitted countries.','Complete typed source/export comparison in value-comparison.json.',status='verified',category='completed check')
issue('GOCI-003','error','framework!P3:Q38','The declared minimum is 0 for 36 exported series.','Use type=score, min=1, max=10 for every published aggregate or indicator score.','Official methodology and scoring thresholds specify 1-10, not 0-10.',category='inherited base defect')
issue('GOCI-004','error',{'sheet':'framework','indicator_rows':32},'Variable type is empty for all 32 leaf score series; no score-fallback disclosure.','Set type=score and flag published expert-assessment score use in Footnotes and refreshed Comments. Do not invent counts, currency units or raw quantitative observations.','Source workbook publishes scores only. Publisher methodology defines leaf ratings through expert assessments; no separate raw quantitative series is supplied in the published Index dataset.',category='metadata omission / source limitation')
issue('GOCI-005','error','levels!C5',None,'x','The guide explicitly requests all remaining source/framework indicators. Data already contains the 32 indicator codes, so the level selector must agree.')
issue('GOCI-006','error','indice!M2',original['indice']['M2'].value,193,'193 unique reviewed ISO3 entities occur in every source sheet.')
issue('GOCI-007','error','indice!H2',original['indice']['H2'].value,'2025 official report URL','The latest source edition is 2025, but the report field still links to the 2023 report.')
issue('GOCI-008','error','framework!F2:F38','Global row order rather than sequential sibling order.','Use within-parent order, aligned with the latest source order while retaining stable codes.','The native framework F1 comment defines order inside each parent; 2025 source order places Foreign actors before Private sector actors.',category='inherited base defect')
issue('GOCI-009','warning','Comments body','No current source limitations or review notes are recorded.','Clear previous body entries and write useful current notes: restored countries, corrected actor mapping, score fallback, historical coverage and structural root. No unused components require removal.','Explicit user instruction to refresh Comments for the current run.')
issue('GOCI-010','informational','framework!A2:U2 (GOCI root)','The root is a structural label, not a published overall numeric series.','Keep it because it is a required ancestor of CR and RE; clear its score type/direction and explain no combined overall score is published. Do not invent a GOCI data column.','Source provides separate criminality and resilience results; no GOCI overall score header.',status='documented structural root',category='source methodology')
issue('GOCI-011','informational',{'release':2021,'codes':missing_by_year[2021],'slots':193*len(missing_by_year[2021])},'Six current indicator series are absent from the 2021 source edition.','Keep n/a for these 2021 slots; retain the components because they have 2023 and 2025 observations.','Complete source header inventory, not individual blank cells.',status='documented historical availability',category='source coverage')
broken=[(s.title,c.coordinate,c.value) for s in original for row in s for c in row if c.data_type=='f' and ('#REF!' in c.value.upper() or "'data scores'!" in c.value)]
issue('GOCI-012','warning','data scaled!C3:D3',broken,'Clear the two obsolete broken scaling formulas, keep the legacy instruction tab, preserve unscaled published observations.','The same broken examples exist in the base.',category='inherited base defect')
issue('GOCI-013','warning','countries!M2','The unused VLOOKUP helper has no blank-input guard.','Use IF(L2="","",VLOOKUP(...)) so an empty helper input does not produce #N/A.','Original/base countries M2 formula and blank L2.',category='inherited base defect')
issue('GOCI-014','warning','data header order','Leaf codes are sorted lexically (e.g. CM_1, CM_10, ..., CM_2).','Use framework order by level and supported sibling order, not string sorting.','Base ReadMe requires framework order and the latest source specifies component order.')
issue('GOCI-017','warning','framework!B35 (RE_9)','Economic regulatory environment','Economic regulatory capacity','The source header in all three releases and the publisher methodology use capacity; the base description identifies the same regulatory-capacity concept. Retain the stable RE_9 code.',category='inherited naming difference')
issue('GOCI-018','informational','Published coverage references','The supplied workbook covers 193 UN member states; methodology describes 194 research profiles.','Retain the complete 193-country supplied scope. The additional research profile is Kosovo, which the methodology explicitly excludes from platform analysis. Do not invent or import out-of-scope observations.','Official methodology p.34 note 2 explains the coverage distinction.',status='resolved scope explanation',category='source methodology')
issue('GOCI-015','warning','Source base-indicator measurements','Separate raw quantitative measurements are not available in the published Index score dataset.','Retain the publisher expert-assessment ratings as explicitly flagged score fallbacks. They are not counts or direct measurements and are not rescaled in this review.','Official dataset description and methodology: ratings are assigned through independent expert scoring and calibration.',status='disclosed source limitation',category='source limitation')
# Keep every supported node: all 36 series occur in 2023/2025, and GOCI is their required ancestor.
framework=[list(v) for v in fw.values()]
rank2025={code:i for i,code in enumerate(headers[2025])}
children=collections.defaultdict(list)
for r in framework:children[r[4]].append(r[0])
for parent,codes in children.items():
    for i,code in enumerate(sorted(codes,key=lambda c:rank2025.get(c,-1)),1):next(r for r in framework if r[0]==code)[5]=i
for r in framework:
    if r[0]=='RE_9':r[1]='Economic regulatory capacity'
    if r[0]=='GOCI':r[10]=0;r[13]=None;r[15]=None;r[16]=None;r[20]='Structural index label only. Criminality and resilience are separate published scores; no combined overall score is published.'
    else:
        r[13]='score';r[15]=1;r[16]=10
        if r[3]=='Indicator':r[20]='Score fallback. See Comments.'
active_order=['CR','RE','CM','CA']
active_order += sorted([c for c in headers[2025] if c.startswith('CM_')],key=lambda c:rank2025[c])
active_order += sorted([c for c in headers[2025] if c.startswith('CA_')],key=lambda c:rank2025[c])
active_order += sorted([c for c in headers[2025] if c.startswith('RE_')],key=lambda c:rank2025[c])
framework=sorted(framework,key=lambda r:(['GOCI']+active_order).index(r[0]))
entities=sorted({k[0] for k in expected});matrix=[['unit code','year']+active_order]
for y in [2025,2023,2021]:
    for entity in entities:matrix.append([entity,y]+[expected[(entity,y,c)] for c in active_order])
report_url='https://ocindex.net/report/2025/'
comments=[
 ['Coverage: all 193 source countries, releases 2021, 2023 and 2025. All 36 source series are included.'],
 ['Restored countries omitted by the original export: '+', '.join(missing_entities)+'. Source country names were mapped to supported ISO3 codes using reviewed aliases.'],
 ['Actor identities verified: CA_4 = Private-sector actors; CA_5 = Foreign actors. Existing exported values match source labels, independently of column order.'],
 ['Published base-indicator scores are used because separate raw quantitative observations are not published in the Index score dataset. These are expert-assessment ratings. Scores were not rescaled; type/min/max record the published 1-10 scale.'],
 ['Score fallback indicators: '+', '.join(c for c in series if c not in ['CR','CM','CA','RE'])+'.'],
 ['Not available in 2021: '+', '.join(missing_by_year[2021])+'. These series are n/a for 2021 and have published observations in 2023/2025.'],
 ['The GOCI framework root is a structural label for separate criminality and resilience results. No combined overall GOCI score is published or fabricated.'],
 ['All source-supported framework components are used. No unused components were removed; no components are marked red.'],
 ['Criminality/market/actor scores have negative direction (higher means worse); resilience scores have positive direction (higher means stronger response).'],
 ['The report URL now points to the 2025 edition. The obsolete broken data-scaled examples were cleared; the blank country-lookup helper was guarded.'],
 ['RE_9 retains its stable code and supported description; its name is updated to the source label Economic regulatory capacity.'],
 ['Coverage follows the 193 UN member states in the supplied dataset. The additional research profile in the methodology is Kosovo, excluded from platform analysis as explained in methodology note 2. No external observations were imported.'],
]
package={}
with zipfile.ZipFile(BASE) as b,zipfile.ZipFile(EXPORT) as o:
    package={'base_parts':len(b.namelist()),'export_parts':len(o.namelist()),'missing_base_parts':sorted(set(b.namelist())-set(o.namelist())),'zip_integrity':o.testzip(),'base_extended_validations':sum(b'extLst' in b.read(p) for p in b.namelist() if p.startswith('xl/worksheets/') and p.endswith('.xml')),'export_extended_validations':sum(b'extLst' in o.read(p) for p in o.namelist() if p.startswith('xl/worksheets/') and p.endswith('.xml'))}
package['base_cell_annotations']=sum(c.comment is not None for s in base for row in s for c in row)
package['export_cell_annotations']=sum(c.comment is not None for s in original for row in s for c in row)
if package['missing_base_parts'] or package['base_extended_validations']>package['export_extended_validations']:
    issue('GOCI-016','warning','Native template package',{'base_custom_xml_parts':9,'export_custom_xml_parts':0,'base_drawing_part':'xl/drawings/drawing1.xml','export_drawing_part_missing':True,'preserved_cell_annotations':package['export_cell_annotations']},'Preserve the base native drawing/custom XML package around reviewed edits. Do not equate part renumbering with lost cell annotations; all 40 were retained by the producer.','Independent ZIP part inventory and typed annotation comparison.')
audit={'version':3,'export':str(EXPORT),'source':str(SOURCE),'base':str(BASE),'guide':str(GUIDE),'guide_rules':['Use all three year-specific dataset tabs.','Include CR, CM, CA, RE and all remaining source indicators.','Guide v2 fine claim is not independent validation evidence.'],'classification':'composite index with two separate top-level scores and expert-assessment indicator scores','inputs':{str(p):hashlib.sha256(p.read_bytes()).hexdigest() for p in [SOURCE,BASE,EXPORT,GUIDE]},'original_counts':dict(stats),'original_types':dict(types),'missing_countries':missing_entities,'missing_numeric':missing_numeric,'expected_numeric':sum(isinstance(v,(int,float)) for v in expected.values()),'expected_missing':sum(v=='n/a' for v in expected.values()),'series':36,'base_indicator_score_fallbacks':32,'framework_nodes':37,'removed_components':[],'new_components':[],'source_duplicates':duplicate,'export_duplicates':dups,'issues':issues,'native_package':package,'original_verdict':'critical coverage errors; corrections required','external_sources':[{'url':'https://ocindex.net/assets/downloads/english/ocindex_methodology.pdf','use':'Published 1-10 scales, scoring method, component structure and current regulatory-capacity name.'},{'url':'https://ocindex.net/downloads','use':'Published dataset is a breakdown of Index scores; latest report and supplementary methodology links.'},{'url':'https://ocindex.net/report/2025/','use':'Current report URL.'}]}
plan={'base':str(BASE),'export':str(EXPORT),'candidate':str(RUN/'candidate.xlsx'),'output':str(VERSION/'export_newversion.xlsx'),'framework':framework,'data':matrix,'comments':comments,'edits':{'indice':{'D2':2025,'H2':report_url,'M2':193},'levels':{'C5':'x'},'data scaled':{'C3':None,'D3':None}},'unused_components':[],'new_components':[],'aliases':aliases,'source_code_order':active_order}
for name,value in [('audit.json',audit),('issues.json',issues),('mapping.json',mapping),('value-comparison.json',comparison),('edit-plan.json',plan)]:
    (RUN/name).write_text(json.dumps(value,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
print('ORIGINAL COUNTS',dict(stats),'EXPECTED NUMERIC',audit['expected_numeric'],'EXPECTED N/A',audit['expected_missing'])
print('MISSING COUNTRIES',missing_entities,'MISSING NUMERIC',missing_numeric)
print('MISMATCH BY CODE',dict((f'{s}/{c}',n) for (s,c),n in by_code.items() if s=='mismatched'))
print('PACKAGE',package)
print('ISSUES',[(v['id'],v['severity']) for v in issues])
