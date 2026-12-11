import json,sys,hashlib,zipfile
from pathlib import Path
import openpyxl
sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).resolve().parent
INDEX=RUN.parents[3]
SOURCE=next((INDEX/'input/source').glob('*.xlsx'))
BASE=next((INDEX/'input/base').glob('*.xlsx'))
EXPORT=RUN.parents[1]/'export.xlsx'
info={'version':3,'guide':(INDEX/'input/user/guide.txt').read_text(),'files':[]}
for path in [SOURCE,BASE,EXPORT]:
    w=openpyxl.load_workbook(path,data_only=False)
    item={'path':str(path),'sha256':hashlib.sha256(path.read_bytes()).hexdigest(),'sheets':[]}
    print('\nFILE',path)
    for s in w:
        rows=[{c.coordinate:c.value for c in r if c.value is not None} for r in s]
        rows=[r for r in rows if r]
        si={'name':s.title,'dimension':s.calculate_dimension(),'nonempty_rows':len(rows),'merged':[str(m) for m in s.merged_cells.ranges],'first_rows':rows[:15],'last_rows':rows[-3:],'formula_cells':{c.coordinate:c.value for r in s for c in r if c.data_type=='f'},'error_cells':{c.coordinate:c.value for r in s for c in r if c.data_type=='e'}}
        if s.title in ['ReadMe','Comments','indice','levels','framework']:si['all_rows']=rows
        item['sheets'].append(si)
        print('SHEET',s.title,s.calculate_dimension(),'rows',len(rows))
        for r in rows[:(5 if path==SOURCE else 3)]:print(json.dumps(dict(list(r.items())[:50]),ensure_ascii=False,default=str)[:6500])
    item['names']={k:v.attr_text for k,v in w.defined_names.items()}
    with zipfile.ZipFile(path) as z:
        item['parts']=z.namelist();item['zip_error']=z.testzip()
        item['header_comments']={p:z.read(p).decode('utf-8') for p in z.namelist() if '/comments' in p.lower() and p.endswith('.xml')}
    info['files'].append(item)
(RUN/'inspection-independent.json').write_text(json.dumps(info,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
