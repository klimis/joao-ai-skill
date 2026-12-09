"""Remove generic-template link/filter residues and apply calculation settings."""
import json
import os
import re
import zipfile
from pathlib import Path
from lxml import etree as ET
root=Path(__file__).resolve().parents[1]
p=json.loads((root/'prepared.json').read_text(encoding='utf-8'))
output=Path(p['Output'])
temporary=root/'tests'/'finalized.tmp.xlsx'
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
q=lambda n:'{'+S+'}'+n
with zipfile.ZipFile(output) as original:
    wb=ET.fromstring(original.read('xl/workbook.xml'))
    audit={'RemovedNames':[],'LocalizedNames':[],'RemovedParts':[]}
    for name in list(wb.find(q('definedNames'))):
        if name.get('name')=='_xlnm._FilterDatabase':
            audit['RemovedNames'].append(dict(name.attrib,Before=name.text))
            name.getparent().remove(name)
        elif re.search(r'\[\d+\]',name.text or ''):
            assert re.sub(r'\[\d+\]','',name.text).split('!')[0].strip("'") in {'levels','(list)'}
            before=name.text
            name.text=re.sub(r'\[\d+\]','',before)
            audit['LocalizedNames'].append({'Name':name.get('name'),'LocalSheetId':name.get('localSheetId'),'Before':before,'After':name.text})
    for entry in original.namelist():
        if entry.startswith('xl/worksheets/') and entry.endswith('.xml'):
            doc=ET.fromstring(original.read(entry))
            assert not any(re.search(r'\[\d+\]',node.text or '') for node in doc.findall('.//'+q('f'))), ('External formula remains',entry)
    external=wb.find(q('externalReferences'))
    if external is not None: wb.remove(external)
    calc=wb.find(q('calcPr'))
    assert calc is not None
    for key,value in {'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001'}.items(): calc.set(key,value)
    rels=ET.fromstring(original.read('xl/_rels/workbook.xml.rels'))
    for rel in list(rels):
        if rel.get('Type','').rsplit('/',1)[-1] in {'externalLink','calcChain'}: rels.remove(rel)
    removed={name for name in original.namelist() if name.startswith('xl/externalLinks/') or name=='xl/calcChain.xml'}
    audit['RemovedParts']=sorted(removed)
    content_types=ET.fromstring(original.read('[Content_Types].xml'))
    for override in list(content_types):
        if override.get('PartName','').lstrip('/') in removed: content_types.remove(override)
    xml=lambda doc:ET.tostring(doc,encoding='UTF-8',xml_declaration=True,standalone=True)
    changed={'xl/workbook.xml':xml(wb),'xl/_rels/workbook.xml.rels':xml(rels),'[Content_Types].xml':xml(content_types)}
    with zipfile.ZipFile(temporary,'w',zipfile.ZIP_DEFLATED) as result:
        for entry in original.infolist():
            if entry.filename not in removed: result.writestr(entry,changed.get(entry.filename,original.read(entry.filename)))
os.replace(temporary,output)
(root/'tests'/'template-cleanup.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(audit,ensure_ascii=False,indent=2))
