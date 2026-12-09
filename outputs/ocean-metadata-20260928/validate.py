import pathlib,json,zipfile,openpyxl,collections
D=pathlib.Path(__file__).parent;P=pathlib.Path(r'C:\Users\klimi\Desktop\ocean')
inputs=json.loads((D/'inputs.json').read_text('utf8'));matches=json.loads((D/'matches.json').read_text('utf8'))
used={m['label'] for m in matches};src=[r for r in inputs['temp-descriptors.xlsx']['rows'][1:] if r[0]]
report=['# Metadata update report','','Matching: within the source priority, using exact labels or individually reviewed spelling and wording matches. Updated indicator_lbl from Indicator, indicator_desc from description, and measurement from Measurement. Priority 1 excluded.','','## All indicator_lbl changes','','| Priority | Previous indicator_lbl | Updated indicator_lbl |','|---|---|---|']
for m in matches:
 if m['oldLabel']!=m['label']:report.append(f'| {m["priority"]} | {m["oldLabel"]} | {m["label"]} |')
report.extend(['','## Validation'])
for i in range(2,5):
 name=f'Priority {i} - New.xlsx'; original=inputs[name]['rows']; updated=openpyxl.load_workbook(D/name,read_only=False)
 s=updated['Metadata']; expected=[list(r) for r in original]
 if i!=3:
  for r in expected:r.insert(4,None)
  expected[0][4]='measurement'
 applied=[m for m in matches if m['file']==name]
 for m in applied:
  expected[m['row']-1][2:5]=[m['label'],m['description'],m['measurement']]
  source=[r for r in src if r[0]==m['label'] and r[3]==i]
  assert len(source)==1 and source[0][1:3]==[m['description'],m['measurement']]
 for rn,row in enumerate(expected,1):
  for cn,value in enumerate(row,1):assert s.cell(rn,cn).value==value,(name,rn,cn,s.cell(rn,cn).value,value)
 with zipfile.ZipFile(P/name) as a,zipfile.ZipFile(D/name) as b:
  assert a.namelist()==b.namelist()
  for part in a.namelist():
   if part!='xl/worksheets/sheet1.xml':assert a.read(part)==b.read(part),(name,part)
  assert b.testzip() is None
 report.append(f'- Priority {i}: updated {len(applied)} of {sum(bool(r[2]) for r in original[1:])} indicator rows; {sum(m["oldLabel"]!=m["label"] for m in applied)} labels changed.')
 print(name,'validated',len(applied),'updates; other package parts byte-identical')
report.extend(['','## Descriptor labels without an exact match in any Priority file'])
for r in src:
 if r[0] not in used:report.append('- '+r[0])
report.extend(['',f'{len(src)} nonblank descriptor rows; {len(used)} matched; {len(src)-len(used)} without an exact match.','All updated values verified against the source. All other workbook package parts are byte-identical.'])
(D/'matching-report.md').write_text('\n'.join(report),encoding='utf8')
print('Descriptors',len(src),'matched',len(used),'unmatched',len(src)-len(used))
