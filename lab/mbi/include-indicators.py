"""Apply the user's level-4 override to the existing converted workbook."""
import json, pathlib, zipfile, copy, os
from lxml import etree as E
p=pathlib.Path(__file__).parent
m=json.loads((p/'mapping.json').read_text(encoding='utf-8-sig'))
out=p/(pathlib.Path(m['BaseFile']).stem+'_newversion.xlsx')
records=json.loads((p/'normalized.json').read_text(encoding='utf-8-sig'))
bykey={(r['Country'],r['Year']):r['Values'] for r in records}
ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
tag=lambda name:'{'+ns['s']+'}'+name
def col(n):
    result=''
    while n:
        n, rem=divmod(n-1,26);result=chr(65+rem)+result
    return result
def value(c):
    return ''.join(c.itertext())
def cell(row, address, v, style):
    c=E.SubElement(row,tag('c'),r=address,s=style)
    if v=='n/a' or not address[0].isalpha():
        c.set('t','inlineStr');E.SubElement(E.SubElement(c,tag('is')),tag('t')).text=v
    else:
        try:float(v)
        except ValueError:
            c.set('t','inlineStr');E.SubElement(E.SubElement(c,tag('is')),tag('t')).text=v
        else:c.set('t','n');E.SubElement(c,tag('v')).text=v
codes=[c['Code'] for c in sorted(m['Components'],key=lambda c:c['Order']) if c['Level']=='Indicator']
assert len(codes)==32
with zipfile.ZipFile(out) as z:
    parts={i.filename:z.read(i.filename) for i in z.infolist()}; infos=z.infolist()
data=E.fromstring(parts['xl/worksheets/sheet7.xml'])
rows=data.find('s:sheetData',ns)
header=rows[1]; assert len(header)==18, 'Expected aggregate-only output'
header_style=header[2].get('s','0')
for i,code in enumerate(codes,19):cell(header,col(i)+'2',code,header_style)
for row in list(rows)[2:]:
    key=(value(row[0]),value(row[1])); values=bykey[key]
    style=row[2].get('s','0')
    for i,code in enumerate(codes,19):cell(row,col(i)+row.get('r'),values[code],style)
data.find('s:dimension',ns).set('ref','A1:AX2090')
levels=E.fromstring(parts['xl/worksheets/sheet5.xml'])
r=levels.find("s:sheetData/s:row[@r='5']",ns)
c=r.find("s:c[@r='C5']",ns)
if c is None:cell(r,'C5','x',r.find("s:c[@r='B5']",ns).get('s','0'))
else:
    for child in list(c):c.remove(child)
    c.set('t','inlineStr');E.SubElement(E.SubElement(c,tag('is')),tag('t')).text='x'
parts['xl/worksheets/sheet7.xml']=E.tostring(data,encoding='utf-8',xml_declaration=True)
parts['xl/worksheets/sheet5.xml']=E.tostring(levels,encoding='utf-8',xml_declaration=True)
temp=p/'tests'/'with-indicators.tmp.xlsx'
with zipfile.ZipFile(temp,'w',zipfile.ZIP_DEFLATED) as z:
    for info in infos:z.writestr(info,parts[info.filename])
os.replace(temp,out)
note='Explicit user override: include all 32 level-4 Indicator scores in data alongside 16 aggregate scores; levels C5 marked x. All 48 components exported.'
m['Notes']=[note if n.startswith('Data exports Index, Enabler, Dimension only') else n for n in m['Notes']]
m['SelectedLevelsOverride']=['Index','Enabler','Dimension','Indicator']
(p/'mapping.json').write_text(json.dumps(m,indent=2),encoding='utf-8')
reportpath=out.with_suffix('.report.json')
report=json.loads(reportpath.read_text(encoding='utf-8-sig'))
report['Notes']=m['Notes'];report['DataComponents']+=codes
report['VerifiedExportValues']=len(records)*48
report['MissingDataValues']=sum(v=='n/a' for r in records for v in r['Values'].values())
report['PreservedWorkbookParts']-=1
reportpath.write_text(json.dumps(report,indent=2),encoding='utf-8')
print('Added 32 indicator columns, selected Indicator in levels, and updated report.')
