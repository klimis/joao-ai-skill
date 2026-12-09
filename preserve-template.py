"""Preserve native template parts while packaging Artifact Tool-authored sheets."""
import argparse
import copy
import posixpath
import zipfile
from pathlib import Path
from lxml import etree as ET
parser = argparse.ArgumentParser()
for option in ['base', 'authored', 'output', 'sheets']:
    parser.add_argument('--' + option, required=True)
args = parser.parse_args()
base_path, stage_path, out_path = map(Path, [args.base, args.authored, args.output])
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

changed = args.sheets.split(',')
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


