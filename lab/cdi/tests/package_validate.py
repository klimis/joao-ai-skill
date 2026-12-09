"""Package native template parts and independently audit all CDI source/output scores."""
import copy
import hashlib
import json
import math
import posixpath
import subprocess
import sys
import zipfile
from collections import Counter
from pathlib import Path
from lxml import etree as ET
import openpyxl

ROOT=Path(__file__).resolve().parents[1]
PROJECT=ROOT.parents[1]
payload=json.loads((ROOT/'build-input.json').read_text(encoding='utf-8'))
base=ROOT/payload['base']
authored=ROOT/'tests/cdi-authored.xlsx'
preserved=ROOT/'tests/cdi-preserved.xlsx'
output=ROOT/(base.stem+'_newversion.xlsx')
if preserved.exists(): preserved.unlink()
subprocess.run([sys.executable,str(PROJECT/'preserve-template.py'),'--base',str(base),'--authored',str(authored),'--output',str(preserved),'--sheets','indice,levels,framework,data scores,Comments'],check=True)
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
q=lambda n:'{'+NS+'}'+n

def parts(z):
    rels={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    return {s.get('name'):(rels[s.get('{'+RNS+'}id')].lstrip('/') if rels[s.get('{'+RNS+'}id')].startswith('/') else posixpath.normpath('xl/'+rels[s.get('{'+RNS+'}id')])) for s in ET.fromstring(z.read('xl/workbook.xml')).find(q('sheets'))}

def read_cells(z,part):
    root=ET.fromstring(z.read(part))
    shared=[]
    if 'xl/sharedStrings.xml' in z.namelist():
        shared=[''.join(si.itertext()) for si in ET.fromstring(z.read('xl/sharedStrings.xml'))]
    result={}
    for cell in root.iter(q('c')):
        value=cell.find(q('v'))
        v=value.text if value is not None else None
        if cell.get('t')=='s': v=shared[int(v)] if v is not None else None
        elif cell.get('t')=='inlineStr': v=''.join(cell.find(q('is')).itertext())
        elif v is not None and cell.get('t') not in ('str','e','b'):
            v=float(v)
        result[cell.get('r')]=(v,cell)
    return result,root

with zipfile.ZipFile(preserved) as z:
    replacements={}
    p=parts(z)
    workbook=ET.fromstring(z.read('xl/workbook.xml'))
    calc=workbook.find(q('calcPr'))
    if calc is None: calc=ET.SubElement(workbook,q('calcPr'))
    for k,v in {'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1'}.items(): calc.set(k,v)
    replacements['xl/workbook.xml']=ET.tostring(workbook,encoding='UTF-8',xml_declaration=True,standalone=True)
    # Keep native hyperlinks aligned with the two updated metadata URL values.
    idx=ET.fromstring(z.read(p['indice']))
    relpath=posixpath.dirname(p['indice'])+'/_rels/'+posixpath.basename(p['indice'])+'.rels'
    if relpath in z.namelist():
        rels=ET.fromstring(z.read(relpath))
        targets={'H2':'https://www.cgdev.org/publication/commitment-development-index-2025','I2':'https://www.cgdev.org/cdi#/'}
        for link in idx.findall(q('hyperlinks')+'/'+q('hyperlink')):
            if link.get('ref') in targets:
                rid=link.get('{'+RNS+'}id')
                for rel in rels:
                    if rel.get('Id')==rid: rel.set('Target',targets[link.get('ref')])
        replacements[relpath]=ET.tostring(rels,encoding='UTF-8',xml_declaration=True,standalone=True)
    if output.exists(): raise FileExistsError(output)
    with zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as out:
        for entry in z.infolist(): out.writestr(entry,replacements.get(entry.filename,z.read(entry.filename)))

report={'Output':output.name,'Release':2025,'Countries':38,'DataSheet':'data scores','DataSeries':51,'SourceBlocks':50,'NewFrameworkCodes':payload['new'],'MissingFrameworkCodes':payload['missing'],'Notes':payload['notes']}
source_cells=0; cached_formula_checks=0
with zipfile.ZipFile(output) as out, zipfile.ZipFile(base) as original:
    assert out.testzip() is None
    output_parts=parts(out); base_parts=parts(original)
    assert output_parts==base_parts
    data,_=read_cells(out,output_parts['data scores'])
    header=[data[openpyxl.utils.get_column_letter(c)+'2'][0] for c in range(1,54)]
    assert header==['unit code','year']+payload['data_codes']
    actual={}
    for rn in range(3,41):
        iso=data[f'A{rn}'][0];year=data[f'B{rn}'][0]
        assert year==2025 and iso not in actual
        actual[iso]={header[c-1]:data[openpyxl.utils.get_column_letter(c)+str(rn)][0] for c in range(3,54)}
    assert len(actual)==38
    assert not any(ref[0] in 'AB' and ref[1:].isdigit() and int(ref[1:])>40 and value is not None for ref,(value,_) in data.items())
    aliases={'Czechia':'CZE','Slovak Republic':'SVK','UAE':'ARE','Turkey':'TUR','Türkiye':'TUR'}
    lookup,_=read_cells(original,base_parts['countries'])
    country={lookup[f'G{rn}'][0]:lookup[f'H{rn}'][0] for rn in range(2,247) if f'G{rn}' in lookup and f'H{rn}' in lookup}
    country.update(aliases)
    expected_source_keys=set()
    for filename in sorted({m['file'] for m in payload['mapping']}):
        with zipfile.ZipFile(ROOT/filename) as z:
            source_parts=parts(z)
            name=next(n for n in source_parts if n.strip()=='2025')
            cells,_=read_cells(z,source_parts[name])
            headers={int(ref[1:]) for ref,(v,_) in cells.items() if ref.startswith('F') and ref[1:].isdigit() and isinstance(v,str) and v.startswith('Score') and cells.get('E'+ref[1:],(None,None))[0]=='Country'}
            plans=[m for m in payload['mapping'] if m['file']==filename]
            assert headers=={m['header_row'] for m in plans}
            for m in plans:
                h=m['header_row']; code=m['code'];seen=set()
                # Independently recompute the displayed normalization from the actual source input column.
                anchor='H' if code in ['C1','C2','C5'] else 'G'
                best=cells[f'{anchor}{h+1}'][0];worst=cells[f'{anchor}{h+38}'][0]
                for rn in range(h+1,h+39):
                    label=cells[f'E{rn}'][0];iso=country[label];raw,cell=cells[f'F{rn}']
                    assert isinstance(raw,(int,float)) and cell.find(q('f')) is not None
                    assert iso not in seen;seen.add(iso)
                    assert math.isclose(actual[iso][code],raw*100,rel_tol=0,abs_tol=1e-11),(filename,rn,code)
                    expected=(cells[f'{anchor}{rn}'][0]-worst)/(best-worst)
                    assert math.isclose(raw,expected,rel_tol=0,abs_tol=1e-11),(filename,rn,raw,expected)
                    assert (iso,code) not in expected_source_keys
                    expected_source_keys.add((iso,code));source_cells+=1;cached_formula_checks+=1
                assert seen==set(actual)
    web=json.loads((ROOT/'overall-2025.json').read_text(encoding='utf-8'))
    for row in web['rows']:
        iso=country[row[0]]
        assert actual[iso]['CDI']==row[1]
        for i in range(1,9): assert abs(actual[iso][f'C{i}']-row[i+1])<=0.5000000001
    fw,fw_xml=read_cells(out,output_parts['framework'])
    codes={fw[f'A{rn}'][0]:rn for rn in range(2,81)}
    assert len(codes)==79
    assert set(codes)=={r[0] for r in payload['framework'][1:]}
    parents={code:fw.get(f'E{rn}',(None,None))[0] for code,rn in codes.items()}
    for code,parent in parents.items():
        assert not parent or parent in codes
        seen=set();cursor=code
        while cursor:
            assert cursor not in seen;seen.add(cursor);cursor=parents[cursor]
    sibling_orders=Counter((parents[code],fw[f'F{rn}'][0]) for code,rn in codes.items())
    assert max(sibling_orders.values())==1
    styles=ET.fromstring(out.read('xl/styles.xml')); xfs=styles.find(q('cellXfs'));fills=styles.find(q('fills'))
    for status,color in [('new','FFC6EFCE'),('missing','FFFFC7CE')]:
        for code in payload[status]:
            rn=codes[code]
            for col in range(1,22):
                cell=fw[openpyxl.utils.get_column_letter(col)+str(rn)][1]
                fill=fills[int(xfs[int(cell.get('s','0'))].get('fillId'))]
                assert fill.find(q('patternFill')+'/'+q('fgColor')).get('rgb')==color
    for code in payload['data_codes']:
        rn=codes[code]
        assert fw[f'K{rn}'][0]==1 and fw[f'N{rn}'][0]=='score'
        assert fw[f'P{rn}'][0]==0 and fw[f'Q{rn}'][0]==100
    levels,_=read_cells(out,output_parts['levels'])
    selected=[levels[f'A{rn}'][0] for rn in range(2,7) if levels.get(f'C{rn}',(None,None))[0]=='x']
    assert selected==['Index','Component','Indicator']
    changed_sheets=['indice','levels','framework','data scores','Comments']
    changed_allowed={output_parts[n] for n in changed_sheets}|{'xl/styles.xml','xl/workbook.xml', 'xl/worksheets/_rels/sheet2.xml.rels'}
    preserved_parts=0
    assert set(out.namelist())==set(original.namelist())
    for part in original.namelist():
        if part not in changed_allowed:
            assert out.read(part)==original.read(part),part
            preserved_parts+=1
    for name in output_parts:
        root=ET.fromstring(out.read(output_parts[name]))
        # All new or changed data-sheet values must be ordinary typed numeric cells.
        if name=='data scores':
            assert not root.findall('.//'+q('f'))
            assert not root.findall('.//'+q('c')+'[@t="e"]')
    # The existing indicators named range already includes all framework rows.
    workbook=ET.fromstring(out.read('xl/workbook.xml'))
    assert workbook.find(q('calcPr')).get('calcMode')=='autoNoTable'
    named=next(n.text for n in workbook.find(q('definedNames')) if n.get('name')=='indicators')
    assert named=='framework!$A$2:$A$450'
    report.update({'VerifiedSourceScores':source_cells,'IndependentlyRecomputedSourceNormalization':cached_formula_checks,'VerifiedOverallScores':38,'WebsiteComponentComparisons':304,'VerifiedOutputScores':1938,'MissingDataValues':0,'UnrelatedPartsPreservedByteForByte':preserved_parts,'DataColumnSums':{c:sum(row[c] for row in actual.values()) for c in payload['data_codes']}})
for filename,expected in payload['source_hashes'].items(): assert hashlib.sha256((ROOT/filename).read_bytes()).hexdigest()==expected
report['InputsUnchanged']=True
(ROOT/(base.stem+'_newversion.report.json')).write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
(ROOT/'conversion-report.md').write_text('# CDI 2025 conversion\n\n38 countries, 51 score series, 1,938 verified numeric scores.\n\n'+ '\n\n'.join(payload['notes'])+'\n\nValidation: all 1,900 source scores were checked against the original XML cells and independently recomputed from the source normalization inputs. All 38 overall scores match the published website. Country/year and framework codes are unique, all parents are valid, hierarchy is acyclic, sibling order is unique, highlights were verified across complete rows, and all input hashes are unchanged.\n',encoding='utf-8')
print(json.dumps({k:v for k,v in report.items() if k not in ['Notes','DataColumnSums']},indent=2))
