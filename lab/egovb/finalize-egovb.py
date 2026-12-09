"""Package Artifact Tool-authored sheets into the original OOXML container.

Unrelated template parts stay byte-for-byte intact, including native features
that a full-workbook round trip could alter. No scores are authored here.
"""
import copy
import hashlib
import json
import math
from pathlib import Path
import posixpath
import zipfile
from lxml import etree as ET
import openpyxl

directory = Path(__file__).resolve().parent
plan = json.loads((directory / 'conversion-plan.json').read_text(encoding='utf-8'))
base_path = directory / plan['report']['base']
stage_path = directory / 'tests' / 'authored.xlsx'
out_path = base_path.with_name(base_path.stem + '_newversion.xlsx')
if out_path.exists():
    raise FileExistsError(out_path)
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
q = lambda name: '{' + NS + '}' + name

def sheet_parts(z):
    rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    result = {}
    for sheet in ET.fromstring(z.read('xl/workbook.xml')).find(q('sheets')):
        target = rels[sheet.get('{' + RNS + '}id')]
        result[sheet.get('name')] = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
    return result

def xml_bytes(element):
    return ET.tostring(element, encoding='UTF-8', xml_declaration=True, standalone=True)

changed = ['framework', 'data', 'breakdowns', 'levels', 'Comments']
with zipfile.ZipFile(base_path) as original, zipfile.ZipFile(stage_path) as authored:
    base_parts, new_parts = sheet_parts(original), sheet_parts(authored)
    old_styles = ET.fromstring(original.read('xl/styles.xml'))
    new_styles = ET.fromstring(authored.read('xl/styles.xml'))
    offsets = {}
    for section in ['fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs']:
        offsets[section] = len(old_styles.find(q(section)))
    old_formats = old_styles.find(q('numFmts'))
    if old_formats is None:
        old_formats = ET.Element(q('numFmts'), count='0')
        old_styles.insert(0, old_formats)
    next_format = max([163] + [int(f.get('numFmtId')) for f in old_formats]) + 1
    num_map = {}
    for f in new_styles.findall(q('numFmts') + '/' + q('numFmt')):
        old_id = int(f.get('numFmtId'))
        cloned = copy.deepcopy(f)
        cloned.set('numFmtId', str(next_format))
        num_map[old_id] = next_format
        next_format += 1
        old_formats.append(cloned)
    old_formats.set('count', str(len(old_formats)))
    for section in ['fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs']:
        target = old_styles.find(q(section))
        for item in new_styles.find(q(section)):
            cloned = copy.deepcopy(item)
            if section in ['cellStyleXfs', 'cellXfs']:
                for attribute, table in [('fontId', 'fonts'), ('fillId', 'fills'), ('borderId', 'borders')]:
                    if attribute in cloned.attrib:
                        cloned.set(attribute, str(int(cloned.get(attribute)) + offsets[table]))
                if 'numFmtId' in cloned.attrib:
                    n = int(cloned.get('numFmtId'))
                    cloned.set('numFmtId', str(num_map.get(n, n)))
                if section == 'cellXfs' and 'xfId' in cloned.attrib:
                    cloned.set('xfId', str(int(cloned.get('xfId')) + offsets['cellStyleXfs']))
            target.append(cloned)
        target.set('count', str(len(target)))
    shared = ET.fromstring(authored.read('xl/sharedStrings.xml')) if 'xl/sharedStrings.xml' in authored.namelist() else []
    replacements = {'xl/styles.xml': xml_bytes(old_styles)}
    # Retain original worksheet relationships, annotations and validations.
    # Replace only the content/layout nodes intentionally authored with Artifact Tool.
    replace_nodes = ['dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'mergeCells']
    node_order = ['sheetPr','dimension','sheetViews','sheetFormatPr','cols','sheetData','sheetCalcPr','sheetProtection','protectedRanges','scenarios','autoFilter','sortState','dataConsolidate','customSheetViews','mergeCells','phoneticPr','conditionalFormatting','dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst']
    for name in changed:
        dest = ET.fromstring(original.read(base_parts[name]))
        incoming = ET.fromstring(authored.read(new_parts[name]))
        for cell in incoming.findall('.//' + q('c')):
            if cell.get('t') == 's':
                si = shared[int(cell.find(q('v')).text)]
                cell.remove(cell.find(q('v')))
                cell.set('t', 'inlineStr')
                inline = ET.SubElement(cell, q('is'))
                for child in si:
                    inline.append(copy.deepcopy(child))
            if 's' in cell.attrib:
                cell.set('s', str(int(cell.get('s')) + offsets['cellXfs']))
        for row in incoming.findall('.//' + q('row')):
            if 's' in row.attrib:
                row.set('s', str(int(row.get('s')) + offsets['cellXfs']))
        for column in incoming.findall('.//' + q('col')):
            if 'style' in column.attrib:
                column.set('style', str(int(column.get('style')) + offsets['cellXfs']))
        for tag in replace_nodes:
            old = dest.find(q(tag))
            if old is not None:
                dest.remove(old)
            new = incoming.find(q(tag))
            if new is not None:
                position = next((i for i, sibling in enumerate(dest) if node_order.index(ET.QName(sibling).localname) > node_order.index(tag)), len(dest))
                dest.insert(position, copy.deepcopy(new))
        replacements[base_parts[name]] = xml_bytes(dest)
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as result:
        for entry in original.infolist():
            result.writestr(entry, replacements.get(entry.filename, original.read(entry.filename)))

# Verify every cell in the saved file independently of the authoring engine.
book = openpyxl.load_workbook(out_path, read_only=False, data_only=False)
source = openpyxl.load_workbook(directory / plan['report']['source'], read_only=True, data_only=True)
base = openpyxl.load_workbook(base_path, read_only=True, data_only=True)
try:
    data = book['data']
    expected_width = len(plan['columns']) + 2
    assert data.max_column == expected_width
    keys = {}
    for row in data.iter_rows(min_row=4, max_row=len(plan['rows'])+3, max_col=expected_width):
        key = (row[0].value, int(row[1].value))
        assert key not in keys, ('duplicate output entity/year', key)
        keys[key] = [c.value for c in row]
    assert len(keys) == len(plan['rows'])
    lookup = {}
    for i, column in enumerate(plan['columns'], 3):
        assert data.cell(2, i).value == column['id']
        assert data.cell(3, i).value == column['code']
        lookup[(column['code'], column['breakdown'].lower())] = i - 1
    audit = json.loads((directory / 'source-audit.json').read_text())
    audit_by_row = {r['row']: r for r in audit}
    source_checked = excluded_checked = 0
    for row in source['Machine readable format'].iter_rows(min_row=2):
        source_row = row[0].row
        if str(row[3].value).lower() == 'egov_life_events_2023':
            excluded_checked += 1
            assert source_row not in audit_by_row
            continue
        a = audit_by_row[source_row]
        assert a['year'] == int(row[0].value)
        assert a['variable'].lower() == row[2].value.lower()
        assert a['breakdown'].lower() == row[3].value.lower()
        expected = row[5].value
        expected = 'n/a' if expected is None or str(expected).strip() in ['', '.'] else float(expected)
        actual = keys[(a['country'], a['year'])][lookup[(a['component'], a['breakdown'].lower())]]
        if expected == 'n/a':
            assert actual == 'n/a', source_row
        else:
            assert isinstance(actual, (int, float)) and math.isclose(actual, expected, rel_tol=1e-13, abs_tol=1e-12), source_row
        source_checked += 1
    assert source_checked == plan['report']['retainedSourceRows']
    assert excluded_checked == plan['report']['excludedRows']
    grid_checked = 0
    for expected_row in plan['data'][3:]:
        actual = keys[(expected_row[0], int(expected_row[1]))]
        for a, e in zip(actual[2:], expected_row[2:]):
            assert a == e or isinstance(a, (int, float)) and isinstance(e, (int, float)) and math.isclose(a, e, rel_tol=1e-13, abs_tol=1e-12)
            grid_checked += 1
    framework = book['framework']
    actual_fw = {framework.cell(r, 1).value:r for r in range(2, len(plan['framework'])+2)}
    assert set(actual_fw) == {f['cells']['A'] for f in plan['framework']}
    for item in plan['framework']:
        row = actual_fw[item['cells']['A']]
        assert framework.cell(row, 2).value == item['cells']['B']
        assert (framework.cell(row, 5).value or '') == (item['cells'].get('E') or '')
        if item['status'] in ['new','missing']:
            color = 'C6EFCE' if item['status'] == 'new' else 'FFC7CE'
            assert all(str(framework.cell(row,c).fill.fgColor.rgb).endswith(color) for c in range(1,22))
    for item in plan['breakdowns']:
        r = item['id'] + 1
        assert tuple(book['breakdowns'].cell(r,c).value for c in [1,2,3]) == (item['id'], item['group'], item['dimension'])
    assert book['data'].freeze_panes == 'C4'
    regional_rows = 0
    for row in range(4,len(plan['rows'])+4):
        if data.cell(row,1).value in plan['report']['aggregateEntities']:
            assert str(data.cell(row,1).fill.fgColor.rgb).endswith('FFF2CC')
            regional_rows += 1
    # Compare the historical overall/indicator yearly aggregate against old data.
    base_rows = list(base['data'].iter_rows(values_only=True))
    compared = differences = 0
    for r in base_rows[2:]:
        if not r[0] or not r[1]: continue
        key = (r[0], int(r[1]))
        if key not in keys: continue
        for col_index, code in enumerate(base_rows[1][2:], 2):
            loc = lookup.get((code,'egov_life_events'))
            if loc is None or col_index >= len(r): continue
            a,b = keys[key][loc],r[col_index]
            if a == 'n/a' or b is None: continue
            compared += 1
            if not math.isclose(float(a),float(b),rel_tol=1e-10,abs_tol=1e-10): differences += 1
    with zipfile.ZipFile(base_path) as zbase, zipfile.ZipFile(out_path) as zfinal:
        assert set(zbase.namelist()) == set(zfinal.namelist())
        preserved = 0
        for part in zbase.namelist():
            if part not in replacements:
                assert zbase.read(part) == zfinal.read(part), part
                preserved += 1
    report = plan['report']
    report['validation'] = {'sourceRecordsChecked':source_checked,'excludedRecordsChecked':excluded_checked,'outputScoreCellsChecked':grid_checked,'regionalRowsHighlighted':regional_rows,'unmodifiedWorkbookPartsVerified':preserved,'historicalAggregateComparisons':compared,'historicalAggregateDifferences':differences,'previewSheets':['data','framework','breakdowns','levels','Comments'],'nativeExcelUIVerified':False}
    report['notes'].extend(['Source code casing is normalized; EUPlus and EUplus identify the same source aggregate.','Period (.) is treated as the source missing-value marker.','Unrelated template errors in data scaled and country lookup helpers remain unchanged.'])
    report['inputSHA256'] = {p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in [base_path,directory / report['source'], directory / 'guide.txt']}
    report['output'] = out_path.name
    out_path.with_suffix('.report.json').write_text(json.dumps(report,indent=2),encoding='utf-8')
    print(json.dumps(report['validation'],indent=2))
    print(out_path)
finally:
    book.close();source.close();base.close()
