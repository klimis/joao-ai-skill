from pathlib import Path
import json, hashlib, datetime, collections
import openpyxl
RUN=Path(__file__).resolve().parent
JOB=RUN.parents[3];VERSION=RUN.parents[1]
paths={'source':next((JOB/'input/source').glob('*.xlsx')),'base':next((JOB/'input/base').glob('*.xlsx')),'export':VERSION/'export.xlsx'}
def scalar(v):
 return v.isoformat() if isinstance(v,(datetime.datetime,datetime.date)) else v
out={}
for role,path in paths.items():
 w=openpyxl.load_workbook(path,data_only=False);d=openpyxl.load_workbook(path,data_only=True)
 item={'path':str(path),'sha256':hashlib.sha256(path.read_bytes()).hexdigest(),'sheets':{},'names':{k:v.attr_text for k,v in w.defined_names.items()}}
 for s in w:
  rows=[[scalar(c.value) for c in row] for row in s]
  nonempty=[[i+1,row] for i,row in enumerate(rows) if any(v is not None for v in row)]
  item['sheets'][s.title]={'dimensions':s.calculate_dimension(),'merged':list(map(str,s.merged_cells.ranges)),'rows':rows,'formulas':[[c.coordinate,c.value,d[s.title][c.coordinate].value] for row in s for c in row if c.data_type=='f'],'validations':[str(v) for v in s.data_validations.dataValidation],'freeze':s.freeze_panes,'links':[[c.coordinate,c.value,c.hyperlink.target] for row in s for c in row if c.hyperlink]}
  print(role,s.title,s.calculate_dimension(),'merges',len(s.merged_cells.ranges),'formulas',len(item['sheets'][s.title]['formulas']))
  if role=='source':print(json.dumps(nonempty[:8]+nonempty[-2:],ensure_ascii=False))
  elif s.title in ['indice','framework','levels','Comments','ReadMe','categories','breakdowns']:print(json.dumps(nonempty,ensure_ascii=False))
  elif s.title=='data':print(json.dumps(nonempty[:5]+nonempty[-2:],ensure_ascii=False))
 out[role]=item
(RUN/'inspection-independent.json').write_text(json.dumps(out,ensure_ascii=False,indent=2),encoding='utf-8')
(RUN/'inputs.json').write_text(json.dumps({role:{'path':str(path),'sha256':out[role]['sha256']} for role,path in paths.items()},indent=2),encoding='utf-8')
