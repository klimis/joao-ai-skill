import pathlib, json, zipfile, copy, hashlib, collections, warnings, sys
from lxml import etree as E
import openpyxl
warnings.filterwarnings('ignore',category=UserWarning,module='openpyxl')
p=pathlib.Path(__file__).parent
source=p/'Happy-Planet-Index-2006-2025-public-data-set.xlsx'
base=p/'data-hub_index_scoreboard_template_Happy Planet Index 2024 source.xlsx'
output=base.with_name(base.stem+'_newversion.xlsx')
assert not output.exists() or '--replace-output' in sys.argv,'Output already exists'
ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
tag=lambda x:'{'+ns['s']+'}'+x
f=openpyxl.load_workbook(source,data_only=False)
s=openpyxl.load_workbook(source,data_only=True)
b=openpyxl.load_workbook(base,data_only=True)
years=[s['Lookups'].cell(r,1).value for r in range(2,22)]
assert f.defined_names['years'].attr_text=='Lookups!$A$2:$A$21'
assert str(f['1. All countries'].data_validations.dataValidation[0].sqref)=='C5'
assert years==list(range(2006,2026))
countries=[(r,s['1. All countries'].cell(r,3).value) for r in range(10,165)]
assert len(set(c for _,c in countries))==155
lookup={'HPI':('J','P'),'LIF':('G','G'),'LSAT':('H','H'),'ECF':('I','I')}
for row,iso in countries:
 assert f['1. All countries'][f'D{row}'].value==f'=$C$5&C{row}'
 for code,(view,back) in lookup.items():
  assert f['1. All countries'][f'{view}{row}'].value==f'=_xlfn.XLOOKUP($D{row},\'All Data\'!$O:$O,\'All Data\'!${back}:${back},"",0)'
with zipfile.ZipFile(source) as z:
 strings=[]
 if 'xl/sharedStrings.xml' in z.namelist():
  strings=[''.join(x.itertext()) for x in E.fromstring(z.read('xl/sharedStrings.xml'))]
 def text(c):
  v=c.find('s:v',ns)
  if c.get('t')=='s':return strings[int(v.text)]
  if c.get('t')=='inlineStr':return ''.join(c.find('s:is',ns).itertext())
  return v.text if v is not None and v.text is not None else ''
 raw=E.fromstring(z.read('xl/worksheets/sheet7.xml'))
 backend={}
 for r in raw.find('s:sheetData',ns):
  if int(r.get('r'))<3:continue
  cells={''.join(filter(str.isalpha,c.get('r'))):text(c) for c in r}
  if not cells.get('O'):continue
  assert cells['O'] not in backend
  backend[cells['O']]=(r.get('r'),cells)
records=[];unmatched=[]
for year in years:
 for row,iso in countries:
  key=str(year)+iso
  rn,cells=backend.get(key,('',{}))
  if not rn:unmatched.append(key)
  values={code:cells.get(back,'') or 'n/a' for code,(view,back) in lookup.items()}
  records.append({'Country':iso,'Year':str(year),'Values':values,'Evidence':f"1. All countries row {row}, C5={year}; exact key {key}; All Data row {rn or 'not found'}"})
  if year==s['1. All countries']['C5'].value:
   for code,(view,back) in lookup.items():
    cached=s['1. All countries'][f'{view}{row}'].value
    assert (values[code]=='n/a' and cached in (None,'')) or float(values[code])==cached
mapping={'SourceFile':source.name,'BaseFile':base.name,'Guide':'guide.txt','YearSelector':'1. All countries!C5 -> years -> Lookups!A2:A21','Components':{'HPI':'J9 -> All Data P','LIF':'G9 -> All Data G','LSAT':'H9 -> All Data H, replaces LAD','ECF':'I9 -> All Data I, replaces NCF'},'ActiveDataCodes':list(lookup),'AbsentCodes':['LAD','NCF'],'NewCodes':['LSAT','ECF'],'Countries':155,'Years':years,'UnmatchedKeys':unmatched,'ExcludedBackendCountries':['TTO','TWN'],'Method':'Evaluate the exact selected-sheet XLOOKUPs for each validated C5 option; preserve source values and precision. Do not import backend countries absent from the selected sheet.'}
(p/'mapping.json').write_text(json.dumps(mapping,indent=2),encoding='utf8')
(p/'normalized.json').write_text(json.dumps(records,indent=2),encoding='utf8')
with zipfile.ZipFile(base) as z:parts={i.filename:z.read(i) for i in z.infolist()};infos=z.infolist()
styles=E.fromstring(parts['xl/styles.xml']);fills=styles.find('s:fills',ns);xfs=styles.find('s:cellXfs',ns)
fillids={}
for label,color in [('new','FFC6EFCE'),('missing','FFFFC7CE'),('country','FFFFEB9C')]:
 fillids[label]=len(fills);fill=E.SubElement(fills,tag('fill'));pat=E.SubElement(fill,tag('patternFill'),patternType='solid');E.SubElement(pat,tag('fgColor'),rgb=color);E.SubElement(pat,tag('bgColor'),indexed='64')
fills.set('count',str(len(fills)));stylecache={}
def marked(style,label):
 key=(str(style),label)
 if key not in stylecache:
  xf=copy.deepcopy(xfs[int(style)]);xf.set('fillId',str(fillids[label]));xf.set('applyFill','1');stylecache[key]=str(len(xfs));xfs.append(xf)
 return stylecache[key]
def col(n):
 result=''
 while n:n,k=divmod(n-1,26);result=chr(65+k)+result
 return result
def put(row,column,value,style='0'):
 address=column+row.get('r');c=row.find(f"s:c[@r='{address}']",ns)
 if c is None:c=E.SubElement(row,tag('c'),r=address)
 for old in list(c):c.remove(old)
 c.set('s',str(style));v='' if value is None else str(value)
 try:float(v)
 except ValueError:c.set('t','inlineStr');E.SubElement(E.SubElement(c,tag('is')),tag('t')).text=v
 else:c.set('t','n');E.SubElement(c,tag('v')).text=v
 return c
def doc(n):return E.fromstring(parts[f'xl/worksheets/sheet{n}.xml'])
def save(n,d):parts[f'xl/worksheets/sheet{n}.xml']=E.tostring(d,encoding='utf-8',xml_declaration=True)
fw=doc(6);fd=fw.find('s:sheetData',ns)
for rn in (4,5):
 row=fd.find(f"s:row[@r='{rn}']",ns)
 for i in range(1,22):
  c=row.find(f"s:c[@r='{col(i)}{rn}']",ns)
  if c is None:c=put(row,col(i),'',fd[1][1].get('s','0'))
  c.set('s',marked(c.get('s','0'),'missing'))
for rn,vals in [(6,{'A':'LSAT','B':'Life satisfaction','C':'Life satisfaction (Ladder-of-life), measured on a 0-10 scale. Source interpolates gaps between years.','D':'Component','E':'HPI','F':5,'J':'Gallup World Poll, shared in World Happiness Report 2026','K':1,'N':'score','P':0,'Q':10}),(7,{'A':'ECF','B':'Ecological Footprint','C':'Ecological Footprint, in global hectares (gha). Source estimates unavailable values using regression.','D':'Component','E':'HPI','F':6,'J':'York University Ecological Footprint Initiative','K':-1,'M':'gha','N':'indicator'})]:
 row=fd.find(f"s:row[@r='{rn}']",ns)
 if row is None:row=E.SubElement(fd,tag('row'),r=str(rn))
 for i in range(1,22):
  style=marked(fd[1][1].get('s','0'),'new')
  if col(i) in ('B','C','J'):
   xf=copy.deepcopy(xfs[int(style)]);al=xf.find('s:alignment',ns)
   if al is None:al=E.SubElement(xf,tag('alignment'))
   al.set('wrapText','1');al.set('vertical','top');xf.set('applyAlignment','1');style=str(len(xfs));xfs.append(xf)
  put(row,col(i),vals.get(col(i),''),style)
 # New descriptions use wrapped template-style text to remain readable.
 row.set('ht','60');row.set('customHeight','1')
for row in fd:
 cells=sorted(list(row),key=lambda c:(len(''.join(filter(str.isalpha,c.get('r')))),''.join(filter(str.isalpha,c.get('r')))))
 row[:]=cells
fd[:]=sorted(list(fd),key=lambda r:int(r.get('r')))
save(6,fw)
levels=doc(5);row=levels.find("s:sheetData/s:row[@r='3']",ns);put(row,'C','x',row.find("s:c[@r='B3']",ns).get('s','0'));save(5,levels)
data=doc(7);dd=data.find('s:sheetData',ns);first=copy.deepcopy(dd[0]);headerstyle=dd[1][2].get('s','0');idstyle=dd[2][0].get('s','0');scorestyle=dd[2][2].get('s','0');dd.clear();dd.append(first)
formats=styles.find('s:numFmts',ns)
if formats is None:formats=E.Element(tag('numFmts'));styles.insert(0,formats)
fmtid=max([163]+[int(n.get('numFmtId')) for n in formats])+1
E.SubElement(formats,tag('numFmt'),numFmtId=str(fmtid),formatCode='0.0000');formats.set('count',str(len(formats)))
xf=copy.deepcopy(xfs[int(scorestyle)]);xf.set('numFmtId',str(fmtid));xf.set('applyNumberFormat','1');scorestyle=str(len(xfs));xfs.append(xf)
cols=data.find('s:cols',ns)
wide=cols.find("s:col[@min='3']",ns);wide.set('min','7')
cols.insert(2,E.Element(tag('col'),min='3',max='6',width='16',customWidth='1',style=wide.get('style','0')))
header=E.SubElement(dd,tag('row'),r='2')
for i,v in enumerate(['unit code','year']+list(lookup),1):put(header,col(i),v,headerstyle)
for rn,record in enumerate(sorted(records,key=lambda r:(-int(r['Year']),r['Country'])),3):
 row=E.SubElement(dd,tag('row'),r=str(rn))
 for i,v in enumerate([record['Country'],record['Year']]+list(record['Values'].values()),1):
  style=idstyle if i<3 else scorestyle
  if record['Country']=='XKX':style=marked(style,'country')
  put(row,col(i),v,style)
data.find('s:dimension',ns).set('ref','A1:F3102')
save(7,data)
comments=doc(14);cd=comments.find('s:sheetData',ns)
for rn,note in enumerate(['Conversion follows guide.txt: 1. All countries, G/H/I/J, and all 20 C5 year options (2006-2025).','LSAT and ECF replace LAD and NCF in active data. Old framework rows remain red; new rows are green.','Kosovo uses source code XKX, absent from the template ISO3 list. All 20 rows are retained in yellow and may require import review.','C5 lookups evaluated exactly against All Data. Taiwan (TWN) and Trinidad and Tobago (TTO) are absent from the selected sheet and excluded. Unmatched years and source blanks are n/a.'],3):
 row=E.SubElement(cd,tag('row'),r=str(rn));put(row,'A',note,cd[1][0].get('s','0'))
comments.find('s:dimension',ns).set('ref','A1:S6');save(14,comments)
xfs.set('count',str(len(xfs)));parts['xl/styles.xml']=E.tostring(styles,encoding='utf-8',xml_declaration=True)
with zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as z:
 for info in infos:z.writestr(info,parts[info.filename])
report={'Output':output.name,'Rows':len(records),'Countries':155,'Years':years,'DataComponents':list(lookup),'FrameworkComponents':6,'NewComponents':['LSAT','ECF'],'MissingComponents':['LAD','NCF'],'MissingValues':sum(v=='n/a' for r in records for v in r['Values'].values()),'UnmatchedSelectorKeys':unmatched,'Guide':'guide.txt','InputsSHA256':{x.name:hashlib.sha256(x.read_bytes()).hexdigest() for x in [source,base]}}
(p/'conversion-report.json').write_text(json.dumps(report,indent=2),encoding='utf8')
print(json.dumps(report,indent=2))
