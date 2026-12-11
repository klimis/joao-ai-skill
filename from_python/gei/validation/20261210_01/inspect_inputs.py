import json, hashlib, zipfile, sys
from pathlib import Path
from collections import Counter
import openpyxl
sys.stdout.reconfigure(encoding='utf-8')

ROOT = Path(__file__).resolve().parents[2]
RUN = Path(__file__).resolve().parent
files = sorted(p for p in ROOT.rglob('*.xlsx') if 'validation' not in p.parts and not p.name.startswith('~$') and '_newversion' not in p.stem)
manifest = {'scope_override': 'User explicitly identifies base/ as old template, source/ as two datasets, and root workbook as the export; no numbered version supplied.', 'guides': [], 'files': []}
for path in files:
    info = {'path': str(path), 'sha256': hashlib.sha256(path.read_bytes()).hexdigest(), 'sheets': []}
    wb = openpyxl.load_workbook(path, data_only=False)
    vals = openpyxl.load_workbook(path, data_only=True)
    print('\nFILE', path.relative_to(ROOT))
    for ws in wb:
        rows = []
        for row in ws:
            nonempty = {c.coordinate: c.value for c in row if c.value is not None}
            if nonempty:
                rows.append(nonempty)
        sheet = {'name': ws.title, 'dimensions': ws.calculate_dimension(), 'rows': len(rows), 'merged': [str(r) for r in ws.merged_cells.ranges], 'first_rows': rows[:12], 'last_rows': rows[-3:], 'formula_count': sum(c.data_type == 'f' for row in ws for c in row), 'error_cells': {c.coordinate:c.value for row in ws for c in row if c.data_type == 'e'}, 'tables': list(ws.tables), 'validations': len(ws.data_validations.dataValidation)}
        info['sheets'].append(sheet)
        print('SHEET', ws.title, ws.calculate_dimension(), 'nonempty rows',len(rows))
        for row in rows[:6]:
            print(json.dumps(dict(list(row.items())[:12]), ensure_ascii=False, default=str)[:1800])
    info['defined_names'] = {n:str(v) for n,v in wb.defined_names.items()}
    with zipfile.ZipFile(path) as z:
        info['parts'] = z.namelist()
        info['zip_error'] = z.testzip()
    manifest['files'].append(info)
    wb.close(); vals.close()
(RUN/'inspection.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
