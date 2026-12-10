"""Read-only ZIP/XML inventory of this INDICO source/base/export pair."""
import hashlib
import json
import posixpath
import sys
import zipfile
from collections import Counter
from pathlib import Path
from lxml import etree as ET

sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).parent
INDEX=RUN.parents[3]
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
q=lambda n:'{'+NS+'}'+n

def read_book(path):
    result={'path':str(path.resolve()),'sheets':{}}
    with zipfile.ZipFile(path) as z:
        strings=[]
        if 'xl/sharedStrings.xml' in z.namelist():
            strings=[''.join(t.text or '' for t in s.iter(q('t'))) for s in ET.fromstring(z.read('xl/sharedStrings.xml'))]
        wb=ET.fromstring(z.read('xl/workbook.xml'))
        rels={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        result['defined_names']=[{'attributes':dict(n.attrib),'value':n.text} for n in wb.findall(q('definedNames')+'/'+q('definedName'))]
        for sheet in wb.find(q('sheets')):
            target=rels[sheet.get('{'+RNS+'}id')]
            part=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
            doc=ET.fromstring(z.read(part));rows=[];formulas={};errors={}
            for row in doc.findall(q('sheetData')+'/'+q('row')):
                values={}
                for cell in row:
                    ref=cell.get('r');col=''.join(c for c in ref if c.isalpha());kind=cell.get('t','n')
                    v=cell.find(q('v'));value=v.text if v is not None else None
                    if kind=='s':value=strings[int(value)] if value is not None else None
                    elif kind=='inlineStr':value=''.join(t.text or '' for t in cell.iter(q('t')))
                    elif kind=='b':value=value=='1'
                    elif value is not None and kind=='n':
                        value=float(value)
                        if value.is_integer():value=int(value)
                    f=cell.find(q('f'))
                    if f is not None:formulas[ref]={'formula':f.text,'cached':value,'attributes':dict(f.attrib)}
                    if kind=='e':errors[ref]=value
                    if value is not None:values[col]=value
                if values:rows.append({'row':int(row.get('r')),'cells':values})
            result['sheets'][sheet.get('name')]={'part':part,'state':sheet.get('state','visible'),'dimension':doc.find(q('dimension')).get('ref') if doc.find(q('dimension')) is not None else None,'rows':rows,'formulas':formulas,'errors':errors,'merges':[x.get('ref') for x in doc.findall(q('mergeCells')+'/'+q('mergeCell'))],'validations':[dict(x.attrib) for x in doc.findall(q('dataValidations')+'/'+q('dataValidation'))],'hyperlinks':[dict(x.attrib) for x in doc.findall(q('hyperlinks')+'/'+q('hyperlink'))]}
        result['parts']={n:hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist()}
    return result

if __name__=='__main__':
    paths={'source':next((INDEX/'input/source').glob('*.xlsx')),'base':next((INDEX/'input/base').glob('*.xlsx')),'export':INDEX/'output/v1/export.xlsx'}
    result={role:read_book(p) for role,p in paths.items()}
    hashes={str(p.resolve()):hashlib.sha256(p.read_bytes()).hexdigest() for p in paths.values()}
    hashes.update({str(p.resolve()):hashlib.sha256(p.read_bytes()).hexdigest() for p in (INDEX/'output/v1').iterdir() if p.is_file()})
    (RUN/'input-hashes.json').write_text(json.dumps(hashes,indent=2),encoding='utf-8')
    (RUN/'workbook-inspection.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
    for role,book in result.items():
        print('\nBOOK',role,Path(book['path']).name)
        for name,s in book['sheets'].items():
            print('SHEET',repr(name),'dimension',s['dimension'],'nonempty',len(s['rows']),'formulas',len(s['formulas']),'errors',len(s['errors']),'merges',s['merges'][:5])
            count=5 if role=='source' else (100 if name in ['levels','framework','indice'] else 3)
            print(json.dumps(s['rows'][:count],ensure_ascii=False))
