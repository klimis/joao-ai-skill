"""Normalize the first STSCI version against the explicitly supplied blank template."""
from collections import Counter, defaultdict
from pathlib import Path
import hashlib
import json
import math
import warnings
import openpyxl

warnings.filterwarnings('ignore',category=UserWarning,module='openpyxl')
ROOT=Path(__file__).resolve().parent
TEMPLATE=ROOT.parent/'template.xlsx'
SOURCE=ROOT/'ESS_data source.xlsx'
OUTPUT=ROOT/'STSCI_newversion.xlsx'
for path in ROOT.iterdir():
    assert not (path.is_file() and (path.name.lower().startswith('guide') or path.name=='AGENTS.md')), 'Read and apply the newly added local instructions before continuing.'
template=openpyxl.load_workbook(TEMPLATE,data_only=True)
source=openpyxl.load_workbook(SOURCE,data_only=True)
assert source.sheetnames==['Info','Database']
assert template['levels']['C2'].value=='x' and template['levels']['C3'].value=='x' and template['levels']['C4'].value is None
headers=[c.value for c in source['Database'][1]]
rows=[dict(zip(headers,values),_row=r) for r,values in enumerate(source['Database'].iter_rows(min_row=2,values_only=True),2) if any(v is not None for v in values)]
assert len(rows)==9270
REPORT='https://op.europa.eu/en/publication-detail/-/publication/09bdd86e-5e2a-11f1-aa6d-01aa75ed71a1/language-en'
HOME='https://projects.research-and-innovation.ec.europa.eu/en/statistics/performance-indicators/european-startup-scaleup-scoreboard'
PDF='https://outlook.stpi.niar.org.tw/pdfview/2c94808a9e679eca019e826b9fd84aa3'
NAME='Startup and scaleup index'

# Table 1, methodological report 2026, printed pages 13-14. Source labels are retained.
pillars=[
 ('STSCI_1','Framework conditions','Regulation, talent and infrastructure supporting startup and scaleup activity.'),
 ('STSCI_2','Better finance','Financing conditions for startups and scaleups.'),
 ('STSCI_3','Fast market uptake and expansion','Commercialisation, ecosystem expansion and international competitiveness.'),
 ('STSCI_4','Impacts','Startup and scaleup ecosystem outcomes.'),
]
components=[
 ('STSCI_1_1','Innovation-friendly regulation','STSCI_1',[1,2,3]),
 ('STSCI_1_2','Best talent','STSCI_1',[4,5,6]),
 ('STSCI_1_3','Access to infrastructure, networks and services','STSCI_1',[7,8,9]),
 ('STSCI_2_1','VC investments','STSCI_2',[10,11,12,13]),
 ('STSCI_2_2','Business R&D expenditure','STSCI_2',[14]),
 ('STSCI_2_3','Public sector expenditure','STSCI_2',[15,16,17,18]),
 ('STSCI_3_1','Intellectual assets & commercialisation','STSCI_3',[19,20,21]),
 ('STSCI_3_2','Expansion','STSCI_3',[22,23]),
 ('STSCI_3_3','International competitiveness','STSCI_3',[24,25,26,27]),
 ('STSCI_4_1','Startup & Scaleup ecosystem impacts','STSCI_4',[28,29,30,31,32]),
 ('STSCI_4_2','Economic impacts','STSCI_4',[33,34,35]),
 ('STSCI_4_3','Diversity','STSCI_4',[36]),
]
assert sorted(n for _,_,_,ns in components for n in ns)==list(range(1,37))
by_name={}
by_number={}
for r in rows:
    number=r['Indicator number']
    if str(number)=='NA': by_name.setdefault(r['Indicator name'],[]).append(r)
    elif r['Country group']=='eu':
        assert isinstance(number,int) and 1<=number<=36
        by_number.setdefault(number,set()).add(r['Indicator name'])
assert len(by_name)==17 and all(len(v)==1 for v in by_number.values())
labels={n:next(iter(names)) for n,names in by_number.items()}
source_overall='Startup/Scaleup Summary Index'
assert set(by_name)=={source_overall}|{p[1] for p in pillars}|{p[1] for p in components}

lookup={}
for row in template['countries'].iter_rows(min_row=2,values_only=True):
    if row[3]:
        for alias in (row[2],row[3],row[4],row[6]):
            if alias:
                assert alias not in lookup or lookup[alias]==row[3]
                lookup[alias]=row[3]
lookup['EU27_2020']='EU27'
data_definitions=[{'Source':source_overall,'Code':'STSCI','Name':NAME,'Level':'Index','Parent':None,'Order':1}]
data_definitions += [{'Source':name,'Code':code,'Name':name,'Level':'Pillar','Parent':'STSCI','Order':i} for i,(code,name,_) in enumerate(pillars,1)]
data_definitions += [{'Source':name,'Code':code,'Name':name,'Level':'Component','Parent':parent,'Order':int(code.split('_')[-1])} for code,name,parent,_ in components]
definitions=list(data_definitions)
indicator_parent={n:code for code,_,_,numbers in components for n in numbers}
for code,_,_,numbers in components:
    for order,n in enumerate(numbers,1):
        definitions.append({'Source':labels[n],'SourceNumber':n,'Code':f'STSCI_I{n:02}','Name':labels[n],'Level':'Indicator','Parent':code,'Order':order})
assert len(definitions)==53
descriptions={p[0]:p[2] for p in pillars}
descriptions['STSCI']='Composite measure of startup and scaleup ecosystem performance based on 36 underlying indicators.'
framework=[[template['framework'].cell(1,c).value for c in range(1,25)]]
for d in definitions:
    description=descriptions.get(d['Code'],d['Name'])
    footnote=None
    if d.get('SourceNumber')==29:
        footnote='The supplied source notes that later JRC scaleup-estimate revisions are not reflected in this release.'
    framework.append([d['Code'],d['Name'],description,d['Level'],d['Parent'],d['Order'],None,None,None,'European Startup & Scaleup Scoreboard 2026',HOME,1,None,'Score (0-1)',None,2025,'score',None,0,1,None,None,None,footnote])

mapping_by_name={d['Source']:d for d in data_definitions}
records={}; evidence=[]
for r in rows:
    if str(r['Indicator number'])!='NA': continue
    d=mapping_by_name[r['Indicator name']]
    assert r['Country group']=='eu'
    country=lookup[r['Country code']]
    year=r['Year']; value=r['Value']
    assert isinstance(year,int) and year in range(2020,2026)
    assert isinstance(value,(int,float)) and not isinstance(value,bool) and math.isfinite(value) and 0<=value<=1
    record=records.setdefault((country,year),{'Country':country,'Year':str(year),'Values':{},'Evidence':[]})
    assert d['Code'] not in record['Values']
    record['Values'][d['Code']]=value
    record['Evidence'].append(f"{d['Code']}: Database!G{r['_row']}, label F{r['_row']}, country A{r['_row']}, year D{r['_row']}")
    evidence.append({'Country':country,'SourceCountry':r['Country code'],'Year':year,'Code':d['Code'],'Value':value,'SourceRow':r['_row'],'SourceCell':f"Database!G{r['_row']}"})
normalized=[records[k] for k in sorted(records,key=lambda k:(-k[1],k[0]))]
for r in normalized: r['Evidence']='; '.join(r['Evidence'])
assert len(normalized)==168
codes=[d['Code'] for d in data_definitions]
assert all(set(r['Values'])==set(codes) for r in normalized)
data=[[template['data']['A1'].value]+[None]*(len(codes)+1),['unit code','year']+codes]
data += [[r['Country'],int(r['Year'])]+[r['Values'].get(code,'n/a') for code in codes] for r in normalized]
countries=sorted({r['Country'] for r in normalized if r['Country']!='EU27'})
assert len(countries)==27
levels=[['name','level','key',template['levels']['D1'].value],['Index',1,'x',None],['Pillar',2,'x',None],['Component',3,'x',None],['Indicator',4,None,None]]
indice=[[template['indice'].cell(1,c).value for c in range(1,20)],['STSCI',NAME,2026,2026,'Annual','Country',HOME,REPORT,HOME,None,'Measures startup and scaleup ecosystem performance through framework conditions, finance, market uptake and impacts.',36,27,'Index','EISMEA-EU-ECOSYSTEMS@ec.europa.eu',None,None,'Original index scores. Treated and rescaled source values range from 0 to 1. Data years 2020-2025 are already reference-year aligned. Alternative EU-relative scores are not imported.',None]]
developers=[[template['developers'].cell(1,c).value for c in range(1,6)],['EISMEA','European Innovation Council and SMEs Executive Agency','https://eismea.ec.europa.eu/index_en','EU agency responsible for programmes supporting innovation ecosystems and SMEs. It commissioned the European Startup & Scaleup Scoreboard on behalf of the European Commission.','eu']]
categories=[[template['categories'].cell(r,c).value for c in range(1,25)] for r in range(1,46)]
for r in categories:
    for c in range(2,24): r[c]=None
categories[0][2]='choose all that may apply'
categories[1][2]='STSCI'
for row in categories[2:]:
    if str(row[0]) in {'20','21','30','T6','T15'}: row[2]='x'
comments=[[template['Comments']['A1'].value]+[None]*18,[template['Comments']['A2'].value]+[None]*18]
notes=[
 'First version of Startup and scaleup index (project code STSCI). The generic template was used only for structure; all demonstration components, data rows and breakdowns were removed.',
 'Source: ESS_data source.xlsx, Database. Data contains original treated and rescaled Value scores (column G), not EU-relative columns H/I, raw data, numerator values, ranks or performance categories. No new scores were calculated.',
 'All supplied aligned reference years 2020-2025 are retained. The first publication edition is 2026, which is recorded separately from data years.',
 'The index covers 27 EU Member States. EU27_2020 is retained separately under code EU27 and its six rows are highlighted yellow because this is an aggregate, not an ISO3 country.',
 'The supplied source includes raw observations for nine non-EU countries. These are outside this index-only export because no composite scores are supplied for them. All 36 underlying indicators remain in the framework.',
 'The complete framework has 1 Index, 4 Pillars, 12 Components and 36 Indicators. Data includes the first three levels only, following the template instructions. All 53 framework rows are green because this is the first version.',
 'Source flags describe imputation, data breaks and outlier treatment. Value scores already include the published treatment. They are retained without recomputation.',
 'The supplied source warns that post-cutoff JRC revisions to scaleup estimates are not reflected in this release. The published values are retained.',
 'Hierarchy, first release and contact email were checked against the 2026 methodological report (DOI 10.2826/6763581). Indicator 15 belongs to Public sector expenditure, not Business R&D expenditure.',
 'Categories selected for the overall index: SDGs 8 and 9; EC prosperity and competitiveness; Economy and finance; Research and Innovation. These are content classifications, not additional scores.',
]
comments += [[text]+[None]*18 for text in notes]
excluded=Counter()
for r in rows:
    if str(r['Indicator number'])!='NA': excluded['Underlying indicator rows']+=1
assert sum(excluded.values())+len(evidence)==len(rows)
source_review={'PrimaryReport':REPORT,'ReportDOI':'10.2826/6763581','ReportMirrorRead':PDF,'HierarchyEvidence':'Methodological report 2026, section 2.1 / Table 1, printed pages 13-14','ContactEvidence':'Methodological report 2026, imprint, EISMEA Unit I.01','ScoreColumnEvidence':'Source Info rows 8-10','YearEvidence':'Source Info row 5','EditionEvidence':'Official publication metadata: first edition 2026','PublicationPage':'https://op.europa.eu/en/publication-detail/-/publication/d51fff2b-5e29-11f1-aa6d-01aa75ed71a1/language-en'}
mapping={'SourceFile':SOURCE.name,'BaseFile':'../template.xlsx','OutputFile':OUTPUT.name,'FirstVersion':True,'DisplayName':NAME,'IndexCode':'STSCI','Guides':[],'Sheets':[],'NormalizedFile':'normalized.json','SourceSheet':'Database','HeaderRow':1,'CountryColumn':'A','YearColumn':'D','ComponentColumn':'F','ValueColumn':'G','IncludedSourceNumber':'NA (aggregate labels identify components)','SelectedLevels':['Index','Pillar','Component'],'Components':definitions,'CountrySheet':'countries','CountryNameColumn':'E','CountryCodeColumn':'D','CountryAliases':{r['SourceCountry']:r['Country'] for r in evidence},'ExcludedSourceColumns':['H: Value relative to base year','I: Value relative to current year','J: SSI performance group','K: Indicator performance group','L: Country rank','M: Flag','N: Raw data','O: Numerator value','P: Numerator name'],'ExcludedRows':dict(excluded),'Evidence':source_review,'Notes':notes}
prepared={'Template':str(TEMPLATE),'Source':str(SOURCE),'Output':str(OUTPUT),'SHA256':{str(p):hashlib.sha256(p.read_bytes()).hexdigest() for p in [TEMPLATE,SOURCE]},'Sheets':{'indice':indice,'developers':developers,'categories':categories,'levels':levels,'framework':framework,'data':data,'data scaled':[[template['data scaled']['A1'].value]+[None]*28,['unit code','year']+[None]*27],'breakdowns':[[template['breakdowns'].cell(1,c).value for c in range(1,22)]],'Comments':comments},'DataCodes':codes,'Countries':countries,'SourceCells':evidence,'Mapping':mapping,'SourceReview':source_review,'NumericSums':{c:math.fsum(r['Values'][c] for r in normalized) for c in codes}}
for name,value in [('mapping.json',mapping),('normalized.json',normalized),('prepared.json',prepared)]:
    (ROOT/name).write_text(json.dumps(value,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({'Rows':len(normalized),'Countries':len(countries),'Aggregates':['EU27'],'Years':list(range(2020,2026)),'FrameworkComponents':len(definitions),'DataComponents':len(codes),'SourceValues':len(evidence),'ExcludedSourceRows':dict(excluded),'NumericSums':prepared['NumericSums']},indent=2))
