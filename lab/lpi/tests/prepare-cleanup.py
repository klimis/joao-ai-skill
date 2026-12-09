"""Inspect the saved LPI output and plan only the requested cleanup."""
from pathlib import Path
import hashlib
import json
import shutil
import warnings
import openpyxl

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')
root = Path(__file__).resolve().parents[1]
assert (root / 'guide.txt').read_text(encoding='utf-8-sig').strip() == 'use only scores tab for data'
prepared = json.loads((root / 'prepared.json').read_text(encoding='utf-8'))
output = Path(prepared['Output'])
snapshot = root / 'tests' / 'before-cleanup.xlsx'
if snapshot.exists():
    raise FileExistsError(snapshot)
shutil.copy2(output, snapshot)
book = openpyxl.load_workbook(snapshot, data_only=False)
sheet = book['data scores']
rows = [r for r in range(3, sheet.max_row + 1) if sheet.cell(r, 1).value is not None]
assert len(rows) == 161 and rows == list(range(3, 164))
header_columns = [c for c in range(3, sheet.max_column + 1) if sheet.cell(2, c).value is not None]
removed = [c for c in header_columns if all(str(sheet.cell(r, c).value).strip().lower() == 'n/a' for r in rows)]
retained = [1, 2] + [c for c in header_columns if c not in removed]
assert len(removed) == 77 and len(retained) == 13
values = [[sheet.cell(r, c).value for c in retained] for r in range(1, sheet.max_row + 1)]
assert sum(type(v) in (int, float) for r in values[2:163] for v in r[2:]) == 1771
plan = {
    'Input': str(snapshot), 'Output': str(output), 'OriginalSHA256': hashlib.sha256(snapshot.read_bytes()).hexdigest(),
    'OriginalSheets': book.sheetnames, 'OldDataSheet': 'data scores', 'DataSheet': 'data',
    'DeletedSheet': 'data indicators', 'DataRows': rows, 'MaxRow': sheet.max_row,
    'MaxColumn': sheet.max_column, 'RetainedColumns': retained,
    'RemovedColumns': [{'Column': openpyxl.utils.get_column_letter(c), 'Index': c, 'Code': sheet.cell(2, c).value} for c in removed],
    'RetainedCodes': values[1][2:], 'Values': values,
    'InputHashes': prepared['Hashes'],
}
(root / 'tests' / 'cleanup-plan.json').write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding='utf-8')
print(json.dumps({k: plan[k] for k in ['DataSheet', 'MaxRow', 'MaxColumn', 'RetainedCodes']}, indent=2))
print(f'Remove {len(removed)} all-n/a columns; retain 1771 numeric scores.')
