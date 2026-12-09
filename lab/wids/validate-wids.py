"""Validate the saved WIDS output against its source and native template."""
import hashlib
import json
import math
import posixpath
import zipfile
from pathlib import Path
from lxml import etree as ET
import openpyxl

d = Path(__file__).resolve().parent
p = json.loads((d/'conversion-plan.json').read_text())
out = d/(Path(p['base']).stem+'_newversion.xlsx')
b = openpyxl.load_workbook(d/p['base'], data_only=True)
s = openpyxl.load_workbook(d/p['source'], data_only=True)
w = openpyxl.load_workbook(out, data_only=False)
try:
    countries = {str(r[6]).strip():r[3] for r in list(b['countries'].values)[1:] if r[6] and r[3]}
    countries.update({'Czechia':'CZE','United States of America':'USA','EU Average':'EU27'})
    data = w['data']
    populated = [c for row in data for c in row if c.value is not None]
    assert max(c.column for c in populated) == 8 and max(c.row for c in populated) == 34
    assert [data.cell(2,c).value for c in range(3,9)] == p['codes']
    seen = set(); checked = missing = 0
    for rownum, row in enumerate(list(s.active.values)[2:],3):
        iso = countries[row[1].rstrip('* ').strip()]
        assert iso not in seen
        seen.add(iso)
        assert data.cell(rownum,1).value == iso
        assert data.cell(rownum,2).value == row[0] == 2025
        for col, sourcecol in enumerate([7,2,3,4,5,6],3):
            actual, expected = data.cell(rownum,col).value, row[sourcecol]
            if expected is None:
                assert actual == 'n/a'
                missing += 1
            else:
                assert isinstance(actual,(int,float)) and math.isclose(actual,expected,abs_tol=1e-12)
            checked += 1
        if iso == 'EU27':
            assert all(str(data.cell(rownum,c).fill.fgColor.rgb).endswith('FFF2CC') for c in range(1,9))
    assert checked == 192 and missing == 4 and len(seen) == 32
    assert data.freeze_panes == 'C3'
    fw = w['framework']
    assert [r[0] for r in list(fw.values)[1:] if r[0]] == p['codes']
    assert fw['B2'].value == b['framework']['B2'].value
    for r in range(3,8):
        assert [fw.cell(r,c).value for c in [4,5,6]] == ['Dimension','WIDS',r-2]
        assert all(str(fw.cell(r,c).fill.fgColor.rgb).endswith('C6EFCE') for c in range(1,22))
    assert w['indice']['D2'].value == 2026
    assert w['indice']['M2'].value == 31 and w['indice']['L2'].value is None
    assert [w['levels'].cell(2,c).value for c in range(1,4)] == ['Index',1,'x']
    assert [w['levels'].cell(3,c).value for c in range(1,4)] == ['Dimension',2,'x']
    assert all(w['levels'].cell(4,c).value is None for c in range(1,4))
    assert [w['categories'].cell(2,c).value for c in range(4,9)] == p['codes'][1:]
    for f in p['footnotes']:
        assert f['sourceLabel'] in w['Comments']['A7'].value
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    rn = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    with zipfile.ZipFile(d/p['base']) as original, zipfile.ZipFile(out) as result:
        rels = {r.get('Id'):r.get('Target') for r in ET.fromstring(original.read('xl/_rels/workbook.xml.rels'))}
        changed = {'xl/styles.xml'}
        for sheet in ET.fromstring(original.read('xl/workbook.xml')).find(ns+'sheets'):
            if sheet.get('name') in ['framework','data','levels','indice','categories','Comments']:
                target = rels[sheet.get(rn+'id')]
                changed.add(target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target))
        assert set(original.namelist()) == set(result.namelist())
        preserved = 0
        for name in original.namelist():
            if name not in changed:
                assert original.read(name) == result.read(name), name
                preserved += 1
    report = {'base':p['base'],'source':p['source'],'output':out.name,'guide':'guide.txt','guideRules':(d/'guide.txt').read_text(),'edition':2026,'dataYear':2025,'countries':31,'aggregate':'EU27','dataRows':32,'scoreCellsChecked':checked,'numericScores':checked-missing,'missingScores':missing,'newComponents':p['codes'][1:],'removedComponents':p['removedCodes'],'removalReason':'Guide explicitly removes all previous components except overall; therefore no red retained rows.','sourceMarkers':p['footnotes'],'preservedNativeParts':preserved,'notes':['Source Final Score copied without recalculation.','Four blank scores encoded as n/a.','Asterisk definitions are absent from source; marked labels preserved in Comments.','Existing errors in unchanged helper sheets are preserved.','Underlying indicator count is not supplied and has been cleared.'],'inputSha256':{name:hashlib.sha256((d/name).read_bytes()).hexdigest() for name in [p['base'],p['source']]},'validation':'passed'}
    out.with_suffix('.report.json').write_text(json.dumps(report,indent=2),encoding='utf-8')
    print(json.dumps(report,indent=2))
finally:
    b.close();s.close();w.close()
