import openpyxl,json,pathlib,collections
p=pathlib.Path(r'C:\Users\klimi\Desktop\ocean')
out={}
for name in ['temp-descriptors.xlsx']+[f'Priority {i} - New.xlsx' for i in range(2,5)]:
 w=openpyxl.load_workbook(p/name,read_only=True,data_only=False)
 print(name,[(s.title,s.max_row,s.max_column) for s in w])
 s=w['Metadata'] if 'Metadata' in w.sheetnames else w.worksheets[0]
 rows=list(s.values)
 print('HEAD',rows[:2])
 if name=='temp-descriptors.xlsx':
  for num,row in enumerate(rows,1):print(num,row)
 out[name]={'sheet':s.title,'rows':rows}
 w.close()
pathlib.Path(__file__).with_name('inputs.json').write_text(json.dumps(out,ensure_ascii=False,default=str),encoding='utf8')
