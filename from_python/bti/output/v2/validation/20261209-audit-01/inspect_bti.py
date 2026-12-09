import hashlib
import json
import sys
import zipfile
from pathlib import Path
import openpyxl
from lxml import etree as ET

sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).parent
INDEX=RUN.parents[3]
paths={'source':INDEX/'input/source/BTI_2006-2026_Scores.xlsx',
       'base':INDEX/'input/base/data-hub_BTI_Transformation_index_2024.xlsx',
       'export':INDEX/'output/v2/bti-2026.xlsx'}
data={}
hashes={str(p):hashlib.sha256(p.read_bytes()).hexdigest() for p in paths.values()}
for role,path in paths.items():
    wb=openpyxl.load_workbook(path,data_only=True,read_only=False)
    fw=openpyxl.load_workbook(path,data_only=False,read_only=False)
    result={'path':str(path),'sheets':{}}
    for ws in wb:
        rows=[]
        for row in ws.iter_rows():
            cells={c.column_letter:c.value for c in row if c.value is not None}
            if cells: rows.append({'row':row[0].row,'cells':cells})
        formulas={c.coordinate:c.value for row in fw[ws.title].iter_rows() for c in row if c.data_type=='f'}
        errors={c.coordinate:c.value for row in ws.iter_rows() for c in row if c.data_type=='e'}
        result['sheets'][ws.title]={'rows':rows,'max_row':ws.max_row,'max_column':ws.max_column,'merged':[str(x) for x in ws.merged_cells.ranges],
          'formulas':formulas,'errors':errors,'validations':[str(d.sqref) for d in ws.data_validations.dataValidation],
          'freeze_panes':ws.freeze_panes,'tables':list(ws.tables),'conditional_formats':[str(x) for x in ws.conditional_formatting]}
    result['defined_names']={str(k):str(v) for k,v in wb.defined_names.items()}
    with zipfile.ZipFile(path) as z:result['parts']={n:hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist()}
    data[role]=result
    wb.close();fw.close()
(RUN/'input-hashes.json').write_text(json.dumps(hashes,indent=2),encoding='utf-8')
(RUN/'workbook-inspection.json').write_text(json.dumps(data,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
for role,book in data.items():
    print('\n',role,book['path'])
    for name,s in book['sheets'].items():
        print('SHEET',repr(name),'rows',s['max_row'],'cols',s['max_column'],'nonempty',len(s['rows']),'formulas',len(s['formulas']),'errors',s['errors'],'merged',s['merged'][:8])
        if name in ['ReadMe','framework','levels','indice']:
            print(json.dumps(s['rows'],ensure_ascii=False))
        elif role=='source' and name in ['BTI 2026','BTI 2024']:
            print(json.dumps(s['rows'][:10],ensure_ascii=False))
        else: print(json.dumps(s['rows'][:4],ensure_ascii=False))
