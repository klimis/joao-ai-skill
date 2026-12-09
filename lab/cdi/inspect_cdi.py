import json
import sys
from pathlib import Path
import openpyxl
sys.stdout.reconfigure(encoding='utf-8')

ROOT = Path(__file__).parent
result = {}
for path in ROOT.iterdir():
    if path.suffix not in ('.xlsm', '.xlsx') or '_newversion' in path.name or path.name.startswith('~$'):
        continue
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    formula_wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
    info = {'sheets': {}, 'blocks': []}
    for ws in wb:
        rows = list(ws.values)
        nonempty = [(n+1, {openpyxl.utils.get_column_letter(i+1): v for i,v in enumerate(row) if v is not None}) for n,row in enumerate(rows) if any(v is not None for v in row)]
        info['sheets'][ws.title] = {'max_row':ws.max_row,'max_column':ws.max_column,'nonempty_rows':len(nonempty),'first_rows':nonempty[:4]}
        if ws.title.strip() == '2025':
            for idx, (rn, cells) in enumerate(nonempty):
                if cells.get('E') == 'Country' and str(cells.get('F','')).startswith('Score'):
                    context = nonempty[max(0,idx-5):idx+1]
                    scores = []
                    for rown,c in nonempty[idx+1:]:
                        if c.get('E') == 'Country' and str(c.get('F','')).startswith('Score'): break
                        if isinstance(c.get('D'),(int,float)) and isinstance(c.get('E'),str) and isinstance(c.get('F'),(int,float)):
                            scores.append({'row':rown,'country':c['E'],'value':c['F']})
                    info['blocks'].append({'sheet':ws.title,'header_row':rn,'context':context,'scores':scores,'formula':formula_wb[ws.title][f'F{rn+1}'].value})
    if path.suffix == '.xlsx':
        info['framework'] = list(wb['framework'].values)
        info['levels'] = list(wb['levels'].values)
        info['countries'] = list(wb['countries'].values)
    result[path.name] = info
    wb.close(); formula_wb.close()
(ROOT/'inspection.json').write_text(json.dumps(result,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
for file,info in result.items():
    print(file)
    if 'framework' in info:
        for r in info['framework']: print(' | '.join(str(v or '') for v in r[:6]))
    for b in info['blocks']:
        print('HEADER',b['header_row'],'SCORES',len(b['scores']),'FORMULA',b['formula'])
        for rn,c in b['context']: print(rn, {k:v for k,v in c.items() if k in ['D','E','F','G','J','K','L']})
