"""Read both LPI inputs afresh; save typed inspection evidence."""
import hashlib
import json
import warnings
from pathlib import Path
import openpyxl
warnings.filterwarnings('ignore',category=UserWarning,module='openpyxl')
root=Path(__file__).resolve().parent
result=[]
for path in root.glob('*.xlsx'):
    if '_newversion' in path.name or path.name.startswith('~$'): continue
    book=openpyxl.load_workbook(path,data_only=True)
    formulas=openpyxl.load_workbook(path,data_only=False)
    profile={'File':path.name,'SHA256':hashlib.sha256(path.read_bytes()).hexdigest(),'Sheets':[]}
    for sheet in book:
        rows=[{'Row':r[0].row,'Values':[c.value for c in r]} for r in sheet if any(c.value is not None for c in r)]
        item={'Name':sheet.title,'Dimension':sheet.calculate_dimension(),'NonemptyRows':len(rows),'Merges':[str(r) for r in sheet.merged_cells.ranges],'FormulaCount':sum(c.data_type=='f' for row in formulas[sheet.title] for c in row),'Rows':rows}
        profile['Sheets'].append(item)
        if sheet.title=='ReadMe': continue
        elif sheet.title=='framework': display={**item,'Rows':[{'Row':r['Row'],'Values':[v for i,v in enumerate(r['Values']) if i in [0,1,3,4,5]]} for r in rows[:20]]}
        elif 'source' in path.name: display={**item,'Rows':[{'Row':r['Row'],'FirstValues':r['Values'][:16],'LastValues':r['Values'][-4:]} for r in rows[:9]]}
        else: display={**item,'Rows':rows[:3]}
        print(json.dumps({'File':path.name,**display},ensure_ascii=True,default=str))
    result.append(profile)
(root/'inspection.json').write_text(json.dumps(result,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
