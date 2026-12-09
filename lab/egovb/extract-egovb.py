import json
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter

directory = Path(__file__).resolve().parent
source = 'eGovernment_Benchmark_2026__Machine_ source.xlsx'
base = 'data-hub_index_scoreboard_template_eGovernment Benchmark 2024.xlsx'

def rows(sheet):
    result = []
    for number, row in enumerate(sheet.iter_rows(values_only=True), 1):
        cells = {get_column_letter(i): str(value) for i, value in enumerate(row, 1) if value is not None and str(value) != ''}
        if cells:
            result.append({'Number': number, 'Cells': cells})
    return result

s = openpyxl.load_workbook(directory / source, read_only=True, data_only=True)
b = openpyxl.load_workbook(directory / base, read_only=True, data_only=True)
try:
    result = {'Source': source, 'Base': base, 'Guide': (directory / 'guide.txt').read_text(),
              'Metadata': rows(s['Metadata']), 'SourceRows': rows(s['Machine readable format']),
              'BaseFramework': rows(b['framework']), 'BaseCountries': rows(b['countries']),
              'BaseData': rows(b['data']), 'BaseLevels': rows(b['levels'])}
    (directory / 'extracted.json').write_text(json.dumps(result, ensure_ascii=False), encoding='utf-8')
    print(f"Extracted {len(result['SourceRows']) - 1} source records.")
finally:
    s.close()
    b.close()
