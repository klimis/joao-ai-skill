"""Apply the workbook calculation settings without altering other native parts."""
import json
import os
import zipfile
from pathlib import Path
from lxml import etree as ET
root=Path(__file__).resolve().parents[1]
output=Path(json.loads((root/'prepared.json').read_text(encoding='utf-8'))['output'])
temporary=root/'tests'/'calculation-settings.tmp.xlsx'
ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
with zipfile.ZipFile(output) as original:
    workbook=ET.fromstring(original.read('xl/workbook.xml'))
    calc=workbook.find('{'+ns+'}calcPr')
    assert calc is not None
    calc.set('calcMode','autoNoTable')
    calc.set('iterate','1')
    calc.set('iterateCount','100')
    calc.set('iterateDelta','0.001')
    modified=ET.tostring(workbook,encoding='UTF-8',xml_declaration=True,standalone=True)
    with zipfile.ZipFile(temporary,'w',zipfile.ZIP_DEFLATED) as result:
        for entry in original.infolist():
            result.writestr(entry,modified if entry.filename=='xl/workbook.xml' else original.read(entry.filename))
os.replace(temporary,output)
print('Applied calculation settings.')
