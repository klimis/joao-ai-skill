"""Independently verify the final LPI cleanup against source and saved baseline."""
from collections import Counter
from pathlib import Path
import hashlib
import json
import math
import posixpath
import warnings
import zipfile
import openpyxl
from lxml import etree as ET

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')
root = Path(__file__).resolve().parents[1]
plan = json.loads((root / 'tests' / 'cleanup-plan.json').read_text(encoding='utf-8'))
native = json.loads((root / 'tests' / 'cleanup-native-changes.json').read_text(encoding='utf-8'))
prepared = json.loads((root / 'prepared.json').read_text(encoding='utf-8'))
before = openpyxl.load_workbook(plan['Input'], data_only=False)
after = openpyxl.load_workbook(plan['Output'], data_only=False)
source = openpyxl.load_workbook(prepared['Source'], data_only=True)['scores']
assert after.sheetnames == ['data' if name == 'data scores' else name for name in before.sheetnames if name != 'data indicators']
assert len(after.sheetnames) == 13
data = after['data']
assert data.max_column == 13
assert [data.cell(2, c).value for c in range(1, 14)] == ['unit code', 'year', 'LPI', 'P10', 'P11', 'P13', 'P14', 'P15', 'P16', 'P17', 'P18', 'P19', 'P20']
assert [[data.cell(r, c).value for c in range(1, 14)] for r in range(1, plan['MaxRow'] + 1)] == plan['Values']

# Explicit source columns are independent of the extraction mapping and builder.
source_columns = {'LPI': 2, 'P10': 9, 'P11': 10, 'P13': 8, 'P14': 11, 'P15': 12, 'P16': 13, 'P17': 14, 'P18': 15, 'P19': 16, 'P20': 17}
by_country = {source.cell(r, 1).value: r for r in range(2, 163)}
seen = set()
numeric = 0
sums = Counter()
for row in range(3, 164):
    country = data.cell(row, 1).value
    assert country in by_country and country not in seen
    seen.add(country)
    assert data.cell(row, 2).value == 2026
    for col in range(3, 14):
        code = data.cell(2, col).value
        value = data.cell(row, col).value
        assert value == source.cell(by_country[country], source_columns[code]).value, (country, code)
        assert type(value) in (int, float) and math.isfinite(value)
        numeric += 1
        sums[code] += value
assert seen == set(by_country) and numeric == 1771
assert not any(c.value == 'n/a' or c.data_type in {'f', 'e'} for row in data.iter_rows(min_row=3, max_row=163, min_col=3, max_col=13) for c in row)
for code, total in sums.items():
    expected = math.fsum(source.cell(r, source_columns[code]).value for r in by_country.values())
    assert math.isclose(total, expected, rel_tol=0, abs_tol=1e-8)

# All retained cells preserve their original styles and annotations.
for new_col, old_col in enumerate(plan['RetainedColumns'], 1):
    for row in range(1, plan['MaxRow'] + 1):
        old, new = before['data scores'].cell(row, old_col), data.cell(row, new_col)
        assert old._style == new._style, (row, old_col)
        assert (old.comment.text if old.comment else None) == (new.comment.text if new.comment else None)
assert data.freeze_panes == before['data scores'].freeze_panes
assert after['data scaled']['D2'].value == '=framework!$A$6'
assert after['framework']['A6'].value == 'P1'
assert after['data scaled'].sheet_state == before['data scaled'].sheet_state == 'hidden'
old_bad = [(s.title, c.coordinate) for s in before for row in s for c in row if c.data_type == 'f' and '#REF!' in c.value]
new_bad = [(s.title, c.coordinate) for s in after for row in s for c in row if c.data_type == 'f' and '#REF!' in c.value]
assert new_bad == old_bad
assert all(hashlib.sha256(Path(p).read_bytes()).hexdigest() == sha for p, sha in plan['InputHashes'].items())

S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
q = lambda tag: '{' + S + '}' + tag
with zipfile.ZipFile(plan['Input']) as bz, zipfile.ZipFile(plan['Output']) as oz:
    old_names, new_names = set(bz.namelist()), set(oz.namelist())
    assert old_names - new_names == set(native['DeletedParts'])
    assert not new_names - old_names
    unchanged = [name for name in new_names if name not in native['ChangedParts']]
    assert all(bz.read(name) == oz.read(name) for name in unchanged)
    assert len(unchanged) == 75
    assert {name for name in new_names if bz.read(name) != oz.read(name)} == set(native['ChangedParts'])
    wb = ET.fromstring(oz.read('xl/workbook.xml'))
    old_wb = ET.fromstring(bz.read('xl/workbook.xml'))
    calc = wb.find(q('calcPr'))
    assert all(calc.get(k) == v for k, v in {'calcMode': 'autoNoTable', 'iterate': '1', 'iterateCount': '100', 'iterateDelta': '0.001'}.items())
    old_titles = [s.get('name') for s in old_wb.find(q('sheets'))]
    new_titles = [s.get('name') for s in wb.find(q('sheets'))]
    for old_name in old_wb.find(q('definedNames')):
        local = old_name.get('localSheetId')
        target_sheet = old_titles[int(local)] if local is not None else None
        candidates = [n for n in wb.find(q('definedNames')) if n.get('name') == old_name.get('name') and (new_titles[int(n.get('localSheetId'))] if n.get('localSheetId') is not None else None) == target_sheet]
        assert len(candidates) == 1 and candidates[0].text == old_name.text
    # Check every internal package relationship after dropping the sheet.
    for name in new_names:
        if not name.endswith('.rels'):
            continue
        if name == '_rels/.rels':
            owner = ''
        else:
            prefix, filename = name.rsplit('/_rels/', 1)
            owner = prefix + '/' + filename[:-5]
        for rel in ET.fromstring(oz.read(name)):
            if rel.get('TargetMode') == 'External':
                continue
            target = rel.get('Target')
            resolved = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(owner), target))
            assert resolved in new_names, (name, resolved)
    assert not any(b"'data scores'!" in oz.read(name) or b"'data indicators'!" in oz.read(name) for name in new_names if name.startswith('xl/worksheets/') and name.endswith('.xml'))

result = {
    'Passed': True, 'Output': plan['Output'], 'DeletedSheet': 'data indicators', 'RenamedSheet': {'Before': 'data scores', 'After': 'data'},
    'RemovedAllNAColumns': 77, 'RemovedCodes': [c['Code'] for c in plan['RemovedColumns']],
    'RemainingScoreColumns': 11, 'Countries': 161, 'Releases': [2026], 'NumericScores': numeric, 'MissingScoreCells': 0,
    'UnchangedNativePartsSinceCleanup': len(unchanged), 'DependencyUpdates': native['DependencyUpdates'],
    'RetainedSourceValuesStylesAndComments': True, 'InputHashesUnchanged': True,
    'NamedRangeScopesAndPackageRelationships': 'Passed', 'ExistingHiddenFormulaErrors': [{'Sheet': s, 'Cell': c} for s, c in new_bad],
}
(root / 'tests' / 'cleanup-validation.json').write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
report_path = root / 'conversion-report.json'
report = json.loads(report_path.read_text(encoding='utf-8'))
baseline_report = root / 'tests' / 'before-cleanup-report.json'
if not baseline_report.exists():
    baseline_report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
report.update({'DataComponentColumns': 11, 'MissingScoreCells': 0, 'UnchangedNativeParts': len(unchanged), 'Cleanup': result})
report['IndependentChecks'] = [check.replace('All 14,168 exported score cells versus original source', 'All 1,771 retained scores versus original source').replace('Every unrelated native ZIP part byte-for-byte identical', 'All 75 native ZIP parts outside the requested sheet deletion, data compaction and affected references remain byte-for-byte identical') for check in report['IndependentChecks']]
report['Notes'] = [note.replace('populated in data scores. Domain scores are not inserted into data scores.', 'populated in data. Domain scores are excluded from data.').replace('All missing selected legacy columns are n/a; no 2023 base values are carried forward.', 'All 77 selected legacy columns containing only n/a were removed from data as requested; no 2023 base values are carried forward.') for note in report['Notes']]
report['Notes'].append('User cleanup: delete data indicators, rename data scores to data, and remove all-n/a score columns. Missing legacy framework components remain red; current components remain intact.') if not any(n.startswith('User cleanup:') for n in report['Notes']) else None
report['ComputerUse'] = 'Window listing and accessibility reads succeeded. Excel was minimized; activation/clicks failed with coordinate input geometry is unavailable and no cached app state. User closed Excel; file was updated and independently validated. Native Excel reopening was not verified.'
report['FinalWorkbookChecks'].update({'FormulaAndCalculationSettings': 'Score data contain no formulas or error cells. Renamed-sheet references updated. Two pre-existing #REF! formulas in hidden data scaled remain unchanged in meaning.', 'WorksheetOrderAndErrorCache': '13 worksheet parts; package relationships and scoped names checked', 'VisualReview': 'Final compact data rendered for review; native Excel UI control unavailable'})
report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
(root / 'tests' / 'validation.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
print(json.dumps({key: result[key] for key in ['Passed', 'RemovedAllNAColumns', 'RemainingScoreColumns', 'Countries', 'NumericScores', 'MissingScoreCells', 'UnchangedNativePartsSinceCleanup']}, indent=2))
