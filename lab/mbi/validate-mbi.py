import json, pathlib, hashlib, zipfile, collections, warnings
import openpyxl
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')
p=pathlib.Path(__file__).parent
m=json.loads((p/'mapping.json').read_text(encoding='utf-8-sig'))
records=json.loads((p/'normalized.json').read_text(encoding='utf-8-sig'))
s=openpyxl.load_workbook(p/m['SourceFile'],data_only=True)['Index Scores']
raw={(r[0],str(r[3])):r for r in list(s.values)[3:]}
assert len(raw)==s.max_row-3==len(records)==2088
checked=0
for r in records:
    row=raw[(r['Country'],r['Year'])]
    for c in m['Components']:
        v=row[openpyxl.utils.column_index_from_string(c['SourceColumn'])-1]
        n=r['Values'][c['Code']]
        assert (v is None and n=='n/a') or (v is not None and float(n)==v),(r['Country'],r['Year'],c['Code'])
        checked+=1
out=p/(pathlib.Path(m['BaseFile']).stem+'_newversion.xlsx')
audit={'source_to_normalized_cells':checked,'rows':len(raw),'years':dict(sorted(collections.Counter(k[1] for k in raw).items())),'input_sha256':{f:hashlib.sha256((p/f).read_bytes()).hexdigest() for f in (m['SourceFile'],m['BaseFile'])}}
if out.exists():
    b=openpyxl.load_workbook(p/m['BaseFile'],data_only=True)
    w=openpyxl.load_workbook(out,data_only=True)
    d=w['data']; headers=[c.value for c in d[2]][2:]
    selected=[r[0] for r in list(b['framework'].values)[1:] if r[0] and r[3] in ('Index','Enabler','Dimension','Indicator')]
    assert w['levels']['C5'].value=='x'
    assert headers==selected and d.max_row==2090
    bycode={c['Code']:openpyxl.utils.column_index_from_string(c['SourceColumn'])-1 for c in m['Components']}
    found=set(); count=missing=0
    for row in list(d.values)[2:]:
        key=(row[0],str(row[1])); assert key not in found; found.add(key)
        for code,v in zip(headers,row[2:]):
            original=raw[key][bycode[code]]
            assert v==original or (original is None and v=='n/a'),(key,code,v,original)
            assert v=='n/a' or 0<=v<=100
            missing+=v=='n/a';count+=1
    assert found==set(raw)
    fw={r[0]:r for r in list(w['framework'].values)[1:] if r[0]}
    assert len(fw)==48
    for code,r in fw.items():
        seen=set(); cur=code
        while cur:
            assert cur not in seen and cur in fw
            seen.add(cur);cur=fw[cur][4]
    with zipfile.ZipFile(p/m['BaseFile']) as z1,zipfile.ZipFile(out) as z2:
        changed=[n for n in z1.namelist() if z1.read(n)!=z2.read(n)]
        assert set(changed)<= {'xl/worksheets/sheet5.xml','xl/worksheets/sheet6.xml','xl/worksheets/sheet7.xml','xl/styles.xml'}
    audit.update(exported_cells=count,missing_exported_cells=missing,framework_components=len(fw),changed_parts=changed,status='PASS')
(p/'tests').mkdir(exist_ok=True)
(p/'tests'/'validation.json').write_text(json.dumps(audit,indent=2),encoding='utf-8')
print(json.dumps(audit,indent=2))
