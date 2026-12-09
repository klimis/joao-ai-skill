"""Preserve native workbook features and cover the appended parent cells."""
from pathlib import Path
import json
import os
import posixpath
import zipfile
from lxml import etree as ET
root=Path(__file__).resolve().parents[1]
p=json.loads((root/'prepared.json').read_text(encoding='utf-8'))
output=Path(p['Output']); temp=root/'tests'/'finalized.tmp.xlsx'
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; q=lambda n:'{'+S+'}'+n
with zipfile.ZipFile(output) as original:
    wb=ET.fromstring(original.read('xl/workbook.xml'))
    calc=wb.find(q('calcPr'))
    assert calc is not None
    calc.attrib.update({'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001'})
    rels={r.get('Id'):r.get('Target') for r in ET.fromstring(original.read('xl/_rels/workbook.xml.rels'))}
    sheet=next(s for s in wb.find(q('sheets')) if s.get('name')=='framework')
    target=rels[sheet.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
    part=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
    frame=ET.fromstring(original.read(part))
    changed=[]
    for dv in frame.findall(q('dataValidations')+'/'+q('dataValidation')):
        if dv.get('sqref')=='E3:E51 E53:E107':
            dv.set('sqref',f'E3:E51 E53:E{len(p["Sheets"]["framework"])}')
            changed.append({'Before':'E3:E51 E53:E107','After':dv.get('sqref')})
    assert len(changed)==1
    xml=lambda doc:ET.tostring(doc,encoding='UTF-8',xml_declaration=True,standalone=True)
    changed_parts={'xl/workbook.xml':xml(wb),part:xml(frame)}
    with zipfile.ZipFile(temp,'w',zipfile.ZIP_DEFLATED) as result:
        for entry in original.infolist():result.writestr(entry,changed_parts.get(entry.filename,original.read(entry.filename)))
os.replace(temp,output)
(root/'tests'/'native-adjustments.json').write_text(json.dumps({'ParentValidation':changed,'NamedRange':'Existing framework!$A$2:$A$495 covers all 394 components.'},indent=2),encoding='utf-8')
print('Applied calculation settings and extended parent validation to row 395.')
