"""Package the requested LPI cleanup while retaining native workbook features.

Artifact Tool authors the compact score table in tests/cleanup-authored.xlsx.
The original native cells supply their exact numeric XML and formatting when
packaging the verified authored table. Other workbook parts stay unchanged.
"""
from bisect import bisect_left
from copy import deepcopy
from pathlib import Path
import hashlib
import json
import os
import posixpath
import re
import warnings
import zipfile
import openpyxl
from lxml import etree as ET

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')
root = Path(__file__).resolve().parent
plan = json.loads((root / 'tests' / 'cleanup-plan.json').read_text(encoding='utf-8'))
original = Path(plan['Input'])
output = Path(plan['Output'])
assert hashlib.sha256(original.read_bytes()).hexdigest() == plan['OriginalSHA256']
assert hashlib.sha256(output.read_bytes()).hexdigest() == plan['OriginalSHA256'], 'Output changed since inspection'
authored = openpyxl.load_workbook(root / 'tests' / 'cleanup-authored.xlsx', data_only=False)
stage = authored[plan['OldDataSheet']]
assert [[stage.cell(r, c).value for c in range(1, 14)] for r in range(1, plan['MaxRow'] + 1)] == plan['Values']
assert not any(c.value is not None for row in stage for c in row if c.column > 13)

S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
q = lambda tag: '{' + S + '}' + tag
xml = lambda doc: ET.tostring(doc, encoding='UTF-8', xml_declaration=True, standalone=True)
removed_columns = sorted(c['Index'] for c in plan['RemovedColumns'])
removed_set = set(removed_columns)
mapping = {old: new for new, old in enumerate(plan['RetainedColumns'], 1)}

def shifted_column(column):
    assert column not in removed_set
    return column - bisect_left(removed_columns, column)

def point(ref, selection=False):
    match = re.fullmatch(r'(\$?)([A-Z]+)(\$?)(\d+)', ref)
    assert match, ref
    col = openpyxl.utils.column_index_from_string(match[2])
    if col in removed_set:
        assert selection, ref
        while col in removed_set:
            col += 1
    return match[1] + openpyxl.utils.get_column_letter(shifted_column(col)) + match[3] + match[4]

def resolve(owner, target):
    return target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.dirname(owner) + '/' + target)

def relpath(owner):
    return posixpath.dirname(owner) + '/_rels/' + posixpath.basename(owner) + '.rels'

changes = {}
dependency_changes = []
with zipfile.ZipFile(original) as before:
    names = set(before.namelist())
    wb = ET.fromstring(before.read('xl/workbook.xml'))
    rels = ET.fromstring(before.read('xl/_rels/workbook.xml.rels'))
    by_id = {rel.get('Id'): rel for rel in rels}
    sheets = wb.find(q('sheets'))
    sheet_nodes = {sheet.get('name'): sheet for sheet in sheets}
    old_node = sheet_nodes[plan['OldDataSheet']]
    data_part = resolve('xl/workbook.xml', by_id[old_node.get('{' + R + '}id')].get('Target'))
    deleted_node = sheet_nodes[plan['DeletedSheet']]
    deleted_index = list(sheets).index(deleted_node)
    deleted_rid = deleted_node.get('{' + R + '}id')
    deleted_part = resolve('xl/workbook.xml', by_id[deleted_rid].get('Target'))

    # Remove only resources owned exclusively by the deleted worksheet.
    graph = {}
    for owner in names:
        if owner.endswith('.rels'):
            continue
        rp = relpath(owner)
        if rp not in names:
            continue
        edges = {rp}
        for rel in ET.fromstring(before.read(rp)):
            if rel.get('TargetMode') == 'External' or (owner == 'xl/workbook.xml' and rel.get('Id') == deleted_rid):
                continue
            edges.add(resolve(owner, rel.get('Target')))
        graph[owner] = edges
    def closure(seed):
        found = set(seed)
        pending = list(seed)
        while pending:
            for target in graph.get(pending.pop(), set()):
                if target not in found:
                    found.add(target)
                    pending.append(target)
        return found
    deleted_parts = closure({deleted_part})
    shared = {target for owner, edges in graph.items() if owner not in deleted_parts for target in edges if target in deleted_parts}
    deleted_parts -= closure(shared)
    assert deleted_part in deleted_parts

    # Compact native cells and their column dimensions; retain their exact
    # source numeric representations, styles, comments and precision.
    data = ET.fromstring(before.read(data_part))
    for row in data.find(q('sheetData')):
        for cell in list(row):
            column, _ = openpyxl.utils.cell.coordinate_from_string(cell.get('r'))
            index = openpyxl.utils.column_index_from_string(column)
            if index in removed_set:
                row.remove(cell)
            else:
                assert cell.find(q('f')) is None
                cell.set('r', point(cell.get('r')))
        if 'spans' in row.attrib:
            row.set('spans', '1:13')
    dimensions = data.find(q('cols'))
    if dimensions is not None:
        compact = []
        for definition in dimensions:
            attrs = {k: v for k, v in definition.attrib.items() if k not in {'min', 'max'}}
            for col in range(int(definition.get('min')), int(definition.get('max')) + 1):
                if col in removed_set:
                    continue
                new = shifted_column(col)
                if compact and compact[-1][1] + 1 == new and compact[-1][2] == attrs:
                    compact[-1][1] = new
                else:
                    compact.append([new, new, attrs])
        for node in list(dimensions):
            dimensions.remove(node)
        for first, last, attrs in compact:
            ET.SubElement(dimensions, q('col'), min=str(first), max=str(last), **attrs)
    dimension = data.find(q('dimension'))
    if dimension is not None:
        dimension.set('ref', f'A1:M{plan["MaxRow"]}')
    for view in data.findall(q('sheetViews') + '/' + q('sheetView')):
        view.set('tabSelected', '1')
        for node in view.iter():
            for attr in ['activeCell', 'topLeftCell']:
                if node.get(attr):
                    node.set(attr, point(node.get(attr), selection=True))
            if node.get('sqref'):
                node.set('sqref', ' '.join(':'.join(point(part, selection=True) for part in area.split(':')) for area in node.get('sqref').split()))
    changes[data_part] = xml(data)

    old_node.set('name', plan['DataSheet'])
    sheets.remove(deleted_node)
    rels.remove(by_id[deleted_rid])
    for defined in list(wb.find(q('definedNames'))):
        if defined.get('localSheetId') is not None:
            local = int(defined.get('localSheetId'))
            if local == deleted_index:
                wb.find(q('definedNames')).remove(defined)
            elif local > deleted_index:
                defined.set('localSheetId', str(local - 1))
        if defined.text:
            assert "'data indicators'!" not in defined.text
            defined.text = defined.text.replace("'data scores'!", 'data!')
    for view in wb.findall(q('bookViews') + '/' + q('workbookView')):
        view.set('activeTab', str(list(sheets).index(old_node)))
        if int(view.get('firstSheet', '0')) > deleted_index:
            view.set('firstSheet', str(int(view.get('firstSheet')) - 1))
    calc = wb.find(q('calcPr'))
    calc.attrib.update({'calcMode': 'autoNoTable', 'iterate': '1', 'iterateCount': '100', 'iterateDelta': '0.001'})
    changes['xl/workbook.xml'] = xml(wb)
    changes['xl/_rels/workbook.xml.rels'] = xml(rels)

    # Keep the hidden template's references valid when its P1 header no
    # longer has a data column. P1 remains in the preserved framework.
    frame = openpyxl.load_workbook(original, data_only=False)['framework']
    p1_row = next(r for r in range(2, frame.max_row + 1) if frame.cell(r, 1).value == 'P1')
    for name in sorted(names - deleted_parts):
        if not (name.startswith('xl/worksheets/') and name.endswith('.xml')) or name == data_part:
            continue
        doc = ET.fromstring(before.read(name))
        changed = False
        for formula in doc.findall('.//' + q('f')):
            text = formula.text or ''
            assert "'data indicators'!" not in text, (name, text)
            if "'data scores'!" not in text:
                continue
            if text == "'data scores'!D2":
                text = f'framework!$A${p1_row}'
            else:
                def replace_ref(match):
                    return 'data!' + point(match[1])
                text = re.sub(r"'data scores'!(\$?[A-Z]+\$?\d+)", replace_ref, text)
                text = text.replace("'data scores'!", 'data!')
            dependency_changes.append({'Part': name, 'Cell': formula.getparent().get('r'), 'Before': formula.text, 'After': text})
            formula.text = text
            changed = True
        if changed:
            changes[name] = xml(doc)

    content = ET.fromstring(before.read('[Content_Types].xml'))
    for item in list(content):
        if item.get('PartName', '').lstrip('/') in deleted_parts:
            content.remove(item)
    changes['[Content_Types].xml'] = xml(content)
    if 'xl/calcChain.xml' in names:
        # Chain entries use stable sheetId values, not worksheet positions.
        # This template's chain only covers unaffected countries/categories
        # and the retained hidden data-scaled helpers.
        chain = ET.fromstring(before.read('xl/calcChain.xml'))
        chain_sheet = None
        for item in chain:
            chain_sheet = item.get('i', chain_sheet)
            assert chain_sheet not in {deleted_node.get('sheetId'), old_node.get('sheetId')}
    temp = root / 'tests' / 'cleanup-packaged.xlsx'
    with zipfile.ZipFile(temp, 'w', zipfile.ZIP_DEFLATED) as result:
        for entry in before.infolist():
            if entry.filename not in deleted_parts:
                result.writestr(entry, changes.get(entry.filename, before.read(entry.filename)))

test = openpyxl.load_workbook(temp, data_only=False)
assert test.sheetnames == ['data' if name == 'data scores' else name for name in plan['OriginalSheets'] if name != 'data indicators']
assert [[test['data'].cell(r, c).value for c in range(1, 14)] for r in range(1, plan['MaxRow'] + 1)] == plan['Values']
assert test['data'].max_column == 13
os.replace(temp, output)
native = {'ChangedParts': sorted(changes), 'DeletedParts': sorted(deleted_parts), 'DependencyUpdates': dependency_changes}
(root / 'tests' / 'cleanup-native-changes.json').write_text(json.dumps(native, ensure_ascii=False, indent=2), encoding='utf-8')
print(json.dumps({'Output': str(output), 'RemovedColumns': len(removed_columns), 'RemainingScoreColumns': 11, 'NumericScores': 1771, **native}, indent=2))
