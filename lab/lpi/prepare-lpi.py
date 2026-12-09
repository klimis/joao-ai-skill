"""Fresh mapping for the supplied LPI 2026 pair; import only scores."""
from collections import Counter
from pathlib import Path
import hashlib
import json
import math
import warnings
import openpyxl
warnings.filterwarnings('ignore',category=UserWarning,module='openpyxl')
ROOT=Path(__file__).resolve().parent
SOURCE=next(p for p in ROOT.glob('*.xlsx') if 'source' in p.name and '_newversion' not in p.name)
BASE=next(p for p in ROOT.glob('*.xlsx') if 'source' not in p.name and '_newversion' not in p.name)
OUTPUT=ROOT/(BASE.stem+'_newversion.xlsx')
guide=(ROOT/'guide.txt').read_text(encoding='utf-8-sig').strip()
assert guide.lower()=='use only scores tab for data'
source=openpyxl.load_workbook(SOURCE,data_only=True)
base=openpyxl.load_workbook(BASE,data_only=True)
score=source['scores']
assert '2026' in source['Introduction']['B2'].value and 'definitive 2026' in source['Introduction']['D12'].value
headers=[c.value for c in score[1]]
assert headers[:4]==['Iso 3','Prosperity Index','Name','Flag']
assert len(headers)==17 and score.max_row==162
framework=[[base['framework'].cell(r,c).value for c in range(1,22)] for r in range(1,385)]
existing={r[0]:r for r in framework[1:]}
assert len(existing)==383
definitions=[{'Source':'Prosperity Index','Column':'B','Code':'LPI','Name':'Legatum Prosperity Index','Level':'Index','Parent':None,'Order':1,'Status':'existing'}]
domains=[('Development','D4',1),('Freedom','D5',2),('Society','D6',3)]
definitions += [{'Source':name,'Column':openpyxl.utils.get_column_letter(i+5),'Code':code,'Name':name,'Level':'Domain','Parent':'LPI','Order':order,'Status':'new'} for i,(name,code,order) in enumerate(domains)]
pillars=[
 ('Standard of Living','P13','D4',1),('Health','P10','D4',2),('Education','P11','D4',3),
 ('Civil Peace','P14','D5',1),('Freedom of Dissent','P15','D5',2),('Economic Freedom','P16','D5',3),
 ('Integrity of Families','P17','D6',1),('Integrity of Communities','P18','D6',2),('Integrity of Society','P19','D6',3),('Integrity of State','P20','D6',4)]
definitions += [{'Source':name,'Column':openpyxl.utils.get_column_letter(i+8),'Code':code,'Name':name,'Level':'Pillar','Parent':parent,'Order':order,'Status':'existing' if code in existing else 'new'} for i,(name,code,parent,order) in enumerate(pillars)]
assert [d['Source'] for d in definitions]==[headers[1]]+headers[4:]
bycode={d['Code']:d for d in definitions}
for code,row in existing.items():
    if code in bycode:
        d=bycode[code]
        row[4]=d['Parent']; row[5]=d['Order']
        row[9]='Legatum Prosperity Index 2026, scores'
        row[10]=1; row[13]='score'; row[15]=0; row[16]=100
    elif row[3]=='Domain':
        row[5]+=3  # Retain legacy domains after the three current domains in sibling order.
for d in definitions:
    if d['Status']=='new':
        row=[None]*21
        row[:6]=[d['Code'],d['Name'],f"2026 {d['Level'].lower()} in the revised Legatum Prosperity Index.",d['Level'],d['Parent'],d['Order']]
        row[9]='Legatum Prosperity Index 2026, scores'; row[10]=1; row[12]='Score (0-100)'; row[13]='score'; row[15]=0; row[16]=100
        framework.append(row)
missing=[code for code in existing if code not in bycode]
assert len(missing)==380
selected={r[0] for r in base['levels'].iter_rows(min_row=2,values_only=True) if r[2]=='x'}
assert selected=={'Index','Pillar','Element'}
level_rank={r[0]:r[1] for r in base['levels'].iter_rows(min_row=2,values_only=True)}
data_codes=[r[0] for _,r in sorted(enumerate(framework[1:]),key=lambda item:(level_rank[item[1][3]],item[0])) if r[3] in selected]
country_map={r[3]:r[6] for r in base['countries'].iter_rows(min_row=2,values_only=True) if r[3]}
normalized=[]; evidence=[]; flags=[]
for r in range(2,score.max_row+1):
    country=score.cell(r,1).value
    assert country in country_map,(r,country)
    record={'Country':country,'Year':'2026','Values':{},'Evidence':[]}
    for d in definitions:
        cell=score[f"{d['Column']}{r}"]
        value=cell.value
        if value is None or str(value).strip().lower() in {'n/a','na','nan','..',':','-'}: value='n/a'
        else: assert isinstance(value,(int,float)) and math.isfinite(value) and 0<=value<=100,(cell.coordinate,value)
        record['Values'][d['Code']]=value
        record['Evidence'].append(f"{d['Code']}: scores!{cell.coordinate}, country A{r}, release Introduction!B2")
        evidence.append({'Country':country,'Year':2026,'Code':d['Code'],'Value':value,'SourceCell':f'scores!{cell.coordinate}'})
    record['Evidence']='; '.join(record['Evidence'])
    normalized.append(record)
    if score.cell(r,4).value is not None: flags.append({'Country':country,'Flag':score.cell(r,4).value})
normalized.sort(key=lambda r:r['Country'])
assert len({r['Country'] for r in normalized})==161
data=[[base['data scores']['A1'].value]+[None]*(len(data_codes)+1),['unit code','year']+data_codes]
data += [[r['Country'],2026]+[r['Values'].get(code,'n/a') for code in data_codes] for r in normalized]
indice=[[base['indice'].cell(r,c).value for c in range(1,20)] for r in range(1,3)]
indice[1][3]=2026; indice[1][6]='https://www.prosperityindex.com/'
indice[1][7]=indice[1][8]='https://www.prosperityindex.com/reports'
indice[1][10]='Measures prosperity through Development, Freedom and Society, organized into ten pillars. The 2026 edition uses a revised methodology.'
indice[1][11]=160; indice[1][12]=161
indice[1][17]='Original index scores (0-100). Only definitive 2026 scores are imported. The 2026 methodology differs from 2023; do not treat releases as an unchanged-method time series.'
indice[1][18]='Copyright 2026 Legatum Limited. All rights reserved.'
notes=[
 'Guide used: guide.txt — use only scores tab for data. All 17 source sheets were inspected. Ranks and all alternative scoring/weighting tabs are excluded.',
 'The scores tab contains one 2026 cross-section for 161 countries. Release year comes from Introduction!B2/B4 and is not inferred solely from the filename. Country/name/Flag columns are administrative.',
 'The definitive scores use a redesigned framework: Development, Freedom and Society, with ten pillars. New domain codes D4-D6 and eight new pillar codes P13-P20 do not reuse unrelated legacy codes.',
 'P10 Health and P11 Education retain their stable named-pillar identities and move under D4 Development. This is a label/level identity mapping, not a claim that the 2023 and 2026 measurement formulas are equivalent. Existing descriptions are retained.',
 'The base selects Index, Pillar and Element, but not Domain or Indicator. All 14 source series are normalized for audit; only the 11 selected current series are populated in data scores. Domain scores are not inserted into data scores.',
 'All missing selected legacy columns are n/a; no 2023 base values are carried forward. The old 67 Elements and 300 Indicators remain in the framework in red. Red denotes absence from this source, not proof of methodological removal.',
 'The three current domains have sibling orders 1-3; the three retained legacy domains are placed after them at orders 4-6. Original framework row positions and codes are preserved.',
 'No weighting, averaging, scaling, ranks, alternative scenarios or supplementary website scores are imported. Source precision and numeric zeros are preserved.',
 'Metadata latest release and entities are updated to 2026 and 161. The current official About page explicitly states 160 indicators; this replaces the stale base count of 300. The supplied workbook itself has no underlying-indicator inventory.',
 'Unrelated template sheets, native comments, external links and pre-existing helper errors are preserved. The developers/contact entries retain the base metadata and may require separate editorial review.',
 'Base framework descriptions retain their original attribution: Copyright 2023 Legatum Institute Foundation. The current index website states Copyright 2026 Legatum Limited.',
]
comments=[[base['Comments'].cell(r,c).value for c in range(1,20)] for r in range(1,4)]
comments[2][0]='Historical base note: '+str(comments[2][0])
comments += [[note]+[None]*18 for note in notes]
mapping={'SourceFile':SOURCE.name,'BaseFile':BASE.name,'OutputFile':OUTPUT.name,'Guide':{'File':'guide.txt','Text':guide},'Sheets':[],'NormalizedFile':'normalized.json','SourceSheet':'scores','HeaderRow':1,'CountryColumn':'A','NameColumn':'C','FlagColumn':'D','Release':2026,'Components':definitions,'SelectedLevels':sorted(selected,key=lambda k:level_rank[k]),'CountrySheet':'countries','CountryCodeColumn':'D','IgnoredSheets':[s for s in source.sheetnames if s!='scores'],'MissingComponents':missing,'ReusedComponents':['LPI','P10','P11'],'NewComponents':[d['Code'] for d in definitions if d['Status']=='new'],'Notes':notes,'ExternalEvidence':{'Hierarchy':'https://www.prosperityindex.com/methodology','MethodologyBreak':'https://www.prosperityindex.com/faq','IndicatorCount160':'https://www.prosperityindex.com/about','ReportDataURLsAndCopyright':'https://www.prosperityindex.com/reports'}}
prepared={'Source':str(SOURCE),'Base':str(BASE),'Output':str(OUTPUT),'Hashes':{str(path):hashlib.sha256(path.read_bytes()).hexdigest() for path in [SOURCE,BASE]},'Mapping':mapping,'Sheets':{'framework':framework,'data scores':data,'indice':indice,'Comments':comments},'DataCodes':data_codes,'Evidence':evidence,'Flags':flags,'NumericSums':{d['Code']:math.fsum(r['Values'][d['Code']] for r in normalized if isinstance(r['Values'][d['Code']],(int,float))) for d in definitions}}
for name,value in [('mapping.json',mapping),('normalized.json',normalized),('prepared.json',prepared)]: (ROOT/name).write_text(json.dumps(value,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({'Rows':len(normalized),'Years':[2026],'SourceSeries':len(definitions),'DataComponents':len(data_codes),'PopulatedSeries':sum(c in bycode for c in data_codes),'FrameworkComponents':len(framework)-1,'NewComponents':mapping['NewComponents'],'MissingComponents':len(missing),'SourceValues':len(evidence),'ExportedNumericScores':sum(isinstance(v,(int,float)) for row in data[2:] for v in row[2:]),'MissingScores':sum(v=='n/a' for row in data[2:] for v in row[2:])},indent=2))
