import json,sys,hashlib,zipfile
from pathlib import Path
import openpyxl
RUN=Path(__file__).resolve().parent;D=RUN.parents[1]
info=[]
for path in [D/'global-connectedness-scores-ranks-2001-2024.xlsx',D/'data-hub_index_DHL Global Connectedness Index_2023.xlsx',D/'data-hub_index_DHL Global Connectedness Index_2023_newversion.xlsx']:
 w=openpyxl.load_workbook(path,data_only=False);f={'path':str(path),'sha256':hashlib.sha256(path.read_bytes()).hexdigest(),'sheets':[]}
 print('FILE',path.name)
 for s in w:
  rows=[{c.coordinate:c.value for c in r if c.value is not None} for r in s];rows=[r for r in rows if r]
  f['sheets'].append({'name':s.title,'dimension':s.calculate_dimension(),'rows':rows,'formulas':{c.coordinate:c.value for row in s for c in row if c.data_type=='f'},'merged':[str(x) for x in s.merged_cells.ranges]})
  print(s.title,s.calculate_dimension(),len(rows))
  if path.name.startswith('global-'):print(rows[:2])
 f['names']={k:v.attr_text for k,v in w.defined_names.items()}
 with zipfile.ZipFile(path) as z:f['parts']=z.namelist()
 info.append(f)
(RUN/'inspection-independent.json').write_text(json.dumps(info,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
print('INDICE',next(s['rows'] for s in info[1]['sheets'] if s['name']=='indice'))
print('FRAMEWORK',next(s['rows'] for s in info[1]['sheets'] if s['name']=='framework'))
print('LEVELS',next(s['rows'] for s in info[1]['sheets'] if s['name']=='levels'))
