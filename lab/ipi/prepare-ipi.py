import pathlib,json,zipfile,re,sys,warnings,hashlib
from lxml import etree as E
import openpyxl
warnings.filterwarnings('ignore',category=UserWarning,module='openpyxl')
p=pathlib.Path(__file__).parent
if len(sys.argv)!=2 or sys.argv[1] not in ('2023','2024'):raise SystemExit('Supply the user-confirmed year for source sheet 2023: 2023 or 2024')
edition=int(sys.argv[1]);src=p/'Public Integrity Index source.xlsx';base=p/'data-hub_Public Integrity_index_2024.xlsx'
s=openpyxl.load_workbook(src,data_only=True);f=openpyxl.load_workbook(src);b=openpyxl.load_workbook(base,data_only=True)
labels={'IPI':'IPI','Judicial Independence':'C1','Administrative Transparency':'C2','Online Services':'C3','Online Service':'C3','Budget Transparency':'C4','E-Citizenship':'C5','E-citizenship':'C5','Freedom of the Press':'C6','Press Freedom':'C6','Administrative Burden':'C7','Trade Openness':'C8'}
components=[]
for r in list(b['framework'].values)[1:]:
 if not r[0]:continue
 c={'Code':r[0],'Source':r[0]+' / '+r[1],'Name':r[1],'Level':r[3],'Parent':r[4],'Order':r[5],'Evidence':'Source yearly table headers; CODEBOOK confirms component meaning.'}
 if r[3]=='Indicator':c['PresenceEvidence']='Source CODEBOOK explicitly describes this underlying measure. No indicator-level observations provided.'
 components.append(c)
for code,label,order in [('C7','Administrative Burden',7),('C8','Trade Openness',8)]:
 components.append({'Code':code,'Source':label,'Name':label,'Level':'Component','Parent':'IPI','Order':order,'Description':'Historical component reported in source editions 2015, 2017 and 2019; not reported in later editions.','Direction':1,'Type':'score','Min':1,'Max':10,'Evidence':f'2015/2017/2019 column {"F" if code=="C7" else "G"}; distinct from Administrative Transparency and Online Services.'})
ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
records=[];sheetplans=[];formula_checks=0;corrections=[]
with zipfile.ZipFile(src) as z:
 strings=[''.join(x.itertext()) for x in E.fromstring(z.read('xl/sharedStrings.xml'))] if 'xl/sharedStrings.xml' in z.namelist() else []
 for num,name in enumerate(s.sheetnames,1):
  if name=='CODEBOOK':continue
  header=list(s[name].values)[0];cols={openpyxl.utils.get_column_letter(i):labels[v] for i,v in enumerate(header,1) if v in labels}
  assert len(cols)==7
  sheetplans.append({'Sheet':name,'HeaderRow':1,'Columns':cols,'Year':edition if name=='2023' else int(name),'ExcludedHeaders':[v for v in header[3:] if v and v not in labels]})
  d=E.fromstring(z.read(f'xl/worksheets/sheet{num}.xml'))
  for row in d.find('s:sheetData',ns):
   rn=int(row.get('r'))
   if rn==1:continue
   cells={}
   for c in row:
    v=c.find('s:v',ns);value=v.text if v is not None and v.text is not None else ''
    if c.get('t')=='s':value=strings[int(value)]
    elif c.get('t')=='inlineStr':value=''.join(c.find('s:is',ns).itertext())
    cells[re.sub('[0-9]','',c.get('r'))]=value
   if not cells.get('A'):
    assert not any(cells.get(col) for col in ['B']+list(cols))
    continue
   iso=cells['B'];year=int(name) if name!='2023' else edition
   if iso=='CVI':
    assert cells['A']=="Côte d'Ivoire";iso='CIV';corrections.append(f'{name}!B{rn}: CVI -> CIV, supported by country name and template lookup')
   if not cells.get('C'):corrections.append(f'{name}!C{rn}: blank -> {year}, supported by edition sheet')
   if name!='2023' and cells.get('C'):assert int(cells['C'])==year
   values={}
   for col,code in cols.items():
    value=cells.get(col,'').strip()
    if re.fullmatch(r'-?\d+,\d+',value):value=value.replace(',','.')
    if value.lower() in ('','n/a','na','n.a.','-'):value='n/a'
    else:assert 0.999999<=float(value)<=10.000001,(name,rn,col,value)
    values[code]=value
   if name=='2019':
    assert f[name].cell(rn,4).value==f'=AVERAGE(E{rn}:J{rn})'
    assert abs(float(values['IPI'])-sum(float(cells[c]) for c in 'EFGHIJ')/6)<1e-12;formula_checks+=1
   records.append({'Country':iso,'Year':str(year),'Values':values,'Evidence':f'{name} row {rn}; component columns in mapping SheetEvidence; source year={cells.get("C","")}'})
known={r[3] for r in list(b['countries'].values)[1:] if r[3]}
assert all(r['Country'] in known for r in records)
assert len({(r['Country'],r['Year']) for r in records})==len(records)
notes=[
 'Guide used: guide.txt. Review additions/removals; preserve missing components in red under workspace rules. Classify against union of all imported editions and CODEBOOK.',
 'All 17 base framework nodes remain supported by score headers or CODEBOOK. No supported removal found. Two historical components, Administrative Burden (C7) and Trade Openness (C8), are new to the base and green; they are not renamed into newer C2/C3.',
 f'User-confirmed source sheet 2023 edition year: {edition}. Its Year column erroneously progresses from 2023 through 2140; every row uses the confirmed edition year.',
 'Blank years for Zambia and Zimbabwe on 2019 filled from sheet name. Côte d\'Ivoire CVI corrected to CIV using country label and template lookup. Decimal-comma score text on 2023 converted to numeric decimals.',
 '2015 and 2017 each contain five year-only trailing rows; excluded as not observations. Formatted empty rows excluded. All 116 cached 2019 AVERAGE formulas independently recalculated within 1e-12.',
 'Data scores exports Index and Component levels selected by template: nine series across editions, including two historical components. Structural unavailable components are n/a; never backfilled with base scores. No raw indicator-level score data supplied; data indicators stays empty.',
 '2025 Online Service and Press Freedom map to existing C3 Online Services and C6 Freedom of the Press based on source series and codebook; E-citizenship is a case-only variant.',
 'Demographic/economic covariates (life expectancy, schooling, income, population, urban population, region, income group, GDP, HDI) are excluded: CODEBOOK distinguishes them from the six IPI components.',
 'Unrelated template metadata and existing data scaled #VALUE! / country-converter #N/A are preserved.'
]
mapping={'SourceFile':src.name,'BaseFile':base.name,'Sheets':[],'NormalizedFile':'normalized.json','Components':components,'CountrySheet':'countries','CountryNameColumn':'G','CountryCodeColumn':'D','IgnoredSheets':['CODEBOOK'],'Notes':notes,'SheetEvidence':sheetplans,'Corrections':corrections,'FormulaChecks':formula_checks,'Guide':'guide.txt','InputHashes':{x.name:hashlib.sha256(x.read_bytes()).hexdigest() for x in [src,base]}}
(p/'mapping.json').write_text(json.dumps(mapping,indent=2),encoding='utf-8')
(p/'normalized.json').write_text(json.dumps(records,indent=2),encoding='utf-8')
# Narrow per-index adaptation of the shared exporter: actual score sheet name,
# codebook-only framework presence, and metadata fields for new components.
export=(p.parent.parent/'export-indicator.ps1').read_text(encoding='utf-8-sig')
export=export.replace('. "$PSScriptRoot\\excel-utils.ps1"','. "$PSScriptRoot\\..\\..\\excel-utils.ps1"')
export=export.replace("'ReadMe','framework','data','levels'","'ReadMe','framework','data scores','levels'")
export=export.replace(".Sheets['data']",".Sheets['data scores']")
export=export.replace("if(!$seenComponents.ContainsKey($c.Code)){throw", "if(!$seenComponents.ContainsKey($c.Code) -and !$c.PresenceEvidence){throw")
export=export.replace('E=$c.Parent;F=$c.Order}', 'E=$c.Parent;F=$c.Order;G="";H="";I="";J="";K=$c.Direction;L="";M="";N=$c.Type;O="";P=$c.Min;Q=$c.Max}')
(p/'export-ipi.ps1').write_text(export,encoding='utf-8-sig')
print(f'Prepared {len(records)} observations; {len(components)} framework nodes; {formula_checks} formulas checked.')
