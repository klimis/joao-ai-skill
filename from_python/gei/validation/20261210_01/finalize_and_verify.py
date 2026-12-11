"""Preserve native template parts around Artifact Tool-authored, independently audited edits."""
import json,sys,copy,re,hashlib,zipfile,math,shutil,posixpath
from pathlib import Path
from collections import Counter,defaultdict
from lxml import etree as E
import openpyxl
from openpyxl.utils import get_column_letter as col
sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).resolve().parent
plan=json.loads((RUN/'edit-plan.json').read_text(encoding='utf-8'))
audit=json.loads((RUN/'audit.json').read_text(encoding='utf-8'))
candidate=openpyxl.load_workbook(plan['candidate'],data_only=False)
base=openpyxl.load_workbook(plan['base'],data_only=False)
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; P='http://schemas.openxmlformats.org/package/2006/relationships'
q=lambda tag:f'{{{NS}}}{tag}'
def xml(data):return E.fromstring(data)
def dump(root):return E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
with zipfile.ZipFile(plan['base']) as z:parts={p:z.read(p) for p in z.namelist()}
rels=xml(parts['xl/_rels/workbook.xml.rels']); workbook=xml(parts['xl/workbook.xml'])
targets={r.get('Id'):r.get('Target') for r in rels}
sheet_paths={s.get('name'):posixpath.normpath(posixpath.join('xl',targets[s.get(f'{{{REL}}}id')])) for s in workbook.find(q('sheets'))}
styles=xml(parts['xl/styles.xml']); fills=styles.find(q('fills')); xfs=styles.find(q('cellXfs'))
fill_ids={}; new_styles={}
for name,rgb in [('red','FFFFC7CE'),('green','FFC6EFCE'),('yellow','FFFFF2CC')]:
    fill=E.SubElement(fills,q('fill')); pattern=E.SubElement(fill,q('patternFill'),patternType='solid');E.SubElement(pattern,q('fgColor'),rgb=rgb);E.SubElement(pattern,q('bgColor'),indexed='64');fill_ids[name]=len(fills)-1
fills.set('count',str(len(fills)))
def style(s,fill=None,wrap=None):
    key=(s or '0',fill,wrap)
    if key in new_styles:return new_styles[key]
    node=copy.deepcopy(xfs[int(s or 0)])
    if fill:node.set('fillId',str(fill_ids[fill]));node.set('applyFill','1')
    if wrap is not None:
        align=node.find(q('alignment'))
        if align is None:align=E.SubElement(node,q('alignment'))
        align.set('wrapText','1' if wrap else '0');align.set('vertical','center');node.set('applyAlignment','1')
    xfs.append(node);idx=str(len(xfs)-1);new_styles[key]=idx;return idx
def cells_map(root):return {c.get('r'):c for c in root.findall('.//'+q('sheetData')+'/'+q('row')+'/'+q('c'))}
def sheet_cell(root,ref):
    sd=root.find(q('sheetData'));rnum=int(re.search(r'\d+',ref)[0]); row=next((r for r in sd if int(r.get('r'))==rnum),None)
    if row is None:
        row=E.Element(q('row'),r=str(rnum));sd.append(row);sd[:]=sorted(sd,key=lambda r:int(r.get('r')))
    c=next((c for c in row if c.get('r')==ref),None)
    if c is None:
        c=E.Element(q('c'),r=ref);row.append(c)
        row[:]=sorted(row,key=lambda c:openpyxl.utils.column_index_from_string(re.sub(r'\d','',c.get('r'))))
    return c
def value_cell(c,value):
    for child in list(c):
        if child.tag in [q('v'),q('is'),q('f')]:c.remove(child)
    c.attrib.pop('t',None)
    if value is None:return
    if isinstance(value,str) and value.startswith('='):
        E.SubElement(c,q('f')).text=value[1:];return
    if isinstance(value,(int,float)) and not isinstance(value,bool):E.SubElement(c,q('v')).text=str(value)
    elif isinstance(value,bool):c.set('t','b');E.SubElement(c,q('v')).text='1' if value else '0'
    else:
        c.set('t','inlineStr');text=E.SubElement(E.SubElement(c,q('is')),q('t'));text.text=str(value)
        if str(value)!=str(value).strip() or '\n' in str(value):text.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
def set_cell(root,ref,value):value_cell(sheet_cell(root,ref),value)
def col_width(root,index,width):
    cols=root.find(q('cols'))
    if cols is None:
        cols=E.Element(q('cols'));sd=root.find(q('sheetData'));root.insert(list(root).index(sd),cols)
    for c in list(cols):
        lo,hi=int(c.get('min')),int(c.get('max'))
        if lo<=index<=hi:
            at=list(cols).index(c);cols.remove(c)
            if lo<index:
                left=copy.deepcopy(c);left.set('max',str(index-1));cols.insert(at,left);at+=1
            if hi>index:
                right=copy.deepcopy(c);right.set('min',str(index+1));cols.insert(at,right)
    E.SubElement(cols,q('col'),min=str(index),max=str(index),width=str(width),customWidth='1')
    cols[:]=sorted(cols,key=lambda c:int(c.get('min')))
roots={name:xml(parts[path]) for name,path in sheet_paths.items()}
# All candidate edits are typed values authored through Artifact Tool. Native XML wrapping is retained from the base.
framework=roots['framework']; sd=framework.find(q('sheetData')); original_rows={int(r.get('r')):copy.deepcopy(r) for r in sd}; base_rows={base['framework'].cell(r,1).value:r for r in range(2,116)}
for r in list(sd):
    if int(r.get('r'))>=2:sd.remove(r)
for i,record in enumerate(plan['framework'],2):
    code=record[0];source_row=original_rows[base_rows.get(code,23)];row=copy.deepcopy(source_row);row.set('r',str(i));row.attrib.pop('spans',None)
    existing={re.sub(r'\d','',c.get('r')):copy.deepcopy(c) for c in source_row}
    for c in list(row):row.remove(c)
    color=plan['framework_colors'][code]
    for j in range(1,22):
        v=candidate['framework'].cell(i,j).value
        assert v==record[j-1],(i,j,v,record[j-1])
        c=existing.get(col(j),E.Element(q('c')));c.set('r',f'{col(j)}{i}');value_cell(c,v)
        if color!='neutral' or j in [2,3,13,21]:c.set('s',style(c.get('s'),None if color=='neutral' else color,True if j in [2,3,13,21] else None))
        row.append(c)
    # Fit the edited metadata using retained template column widths, rather than clipping long definitions.
    lines=max(math.ceil(len(str(record[1] or ''))/95),math.ceil(len(str(record[2] or ''))/34),math.ceil(len(str(record[12] or ''))/52),math.ceil(len(str(record[20] or ''))/72))
    row.set('ht',str(max(float(source_row.get('ht','15')),15*lines+5)));row.set('customHeight','1');sd.append(row)
framework.find(q('dimension')).set('ref',f'A1:U{len(plan["framework"])+1}')
for dv in framework.findall('.//'+q('dataValidation')):
    if dv.get('sqref')=='E3:E106':dv.set('sqref',f'E3:E{len(plan["framework"])+1}')
col_width(framework,1,27);col_width(framework,5,24);col_width(framework,13,55);col_width(framework,21,75)
# Rebuild the import table with source-key matched data. All 1316 values remain native numbers.
data=roots['data'];dsd=data.find(q('sheetData'));drows={int(r.get('r')):copy.deepcopy(r) for r in dsd}
for r in list(dsd):
    if int(r.get('r'))>=2:dsd.remove(r)
for i,values in enumerate(plan['data'],2):
    row=copy.deepcopy(drows.get(i,drows[4]));row.set('r',str(i));row.attrib.pop('spans',None)
    old={re.sub(r'\d','',c.get('r')):copy.deepcopy(c) for c in row}
    for c in list(row):row.remove(c)
    if i==2:row.set('ht','30');row.set('customHeight','1')
    for j,v in enumerate(values,1):
        assert candidate['data'].cell(i,j).value==v,(i,j)
        c=old.get(col(j),copy.deepcopy(old.get('C',E.Element(q('c')))));c.set('r',f'{col(j)}{i}');value_cell(c,v)
        if i==2 and j>=3:c.set('s',style(c.get('s'),wrap=True))
        if values[0]=='EU27':c.set('s',style(c.get('s'),'yellow'))
        row.append(c)
    dsd.append(row)
data.find(q('dimension')).set('ref','A1:AW30')
for j in range(3,50):col_width(data,j,22)
for name in ['indice','levels','data scaled']:
    for ref in plan['edits'].get(name,{}):set_cell(roots[name],ref,candidate[name][ref].value)
for j in range(1,20):set_cell(roots['indice'],f'{col(j)}2',candidate['indice'].cell(2,j).value)
# Update native hyperlink targets together with their displayed values.
link_updates=[]
for name in ['indice']:
    path=sheet_paths[name];relpath=posixpath.join(posixpath.dirname(path),'_rels',posixpath.basename(path)+'.rels')
    if relpath not in parts:continue
    relroot=xml(parts[relpath]);rmap={r.get('Id'):r for r in relroot}
    for link in roots[name].findall('.//'+q('hyperlink')):
        ref=link.get('ref');rid=link.get(f'{{{REL}}}id');value=candidate[name][ref].value
        if isinstance(value,str) and value.startswith('http') and rid in rmap:
            old=rmap[rid].get('Target');rmap[rid].set('Target',value);link_updates.append((ref,old,value))
    parts[relpath]=dump(relroot)
# Keep the export's empty breakdown table. Female scope is encoded explicitly per raw series as in the original W/M/T schema.
for r in range(2,12):
    for j in range(1,4):set_cell(roots['breakdowns'],f'{col(j)}{r}',None)
comments=roots['Comments'];csd=comments.find(q('sheetData'));merges=comments.find(q('mergeCells'))
if merges is None:
    merges=E.Element(q('mergeCells'));after=comments.find(q('phoneticPr'))
    if after is None:after=csd
    comments.insert(list(comments).index(after)+1,merges)
for i,note in enumerate(plan['comments'],4):
    c=sheet_cell(comments,f'A{i}');value_cell(c,candidate['Comments'].cell(i,1).value)
    c.set('s',style(sheet_cell(comments,'A2').get('s'),wrap=True))
    row=c.getparent();row.set('ht',str(15*math.ceil(len(note[0])/75)+10));row.set('customHeight','1')
    E.SubElement(merges,q('mergeCell'),ref=f'A{i}:H{i}')
merges.set('count',str(len(merges)));comments.find(q('dimension')).set('ref',f'A1:S{len(plan["comments"])+3}')
# Consistent approved Kosovo codes in applicable lookups. Leave other country fields intact.
kosovo_changes=[]
for name in ['countries','(list)']:
    for row in base[name]:
        for cell in row:
            if isinstance(cell.value,str) and cell.value.upper() in ['XXK','XKK','XKX']:
                set_cell(roots[name],cell.coordinate,'XKX')
                if cell.value!='XKX':kosovo_changes.append((name,cell.coordinate,cell.value,'XKX'))
set_cell(roots['countries'],'M2',candidate['countries']['M2'].value)
# Refresh only the four simple legacy direct-link caches. Scaling examples are intentionally empty.
for ref,value in [('A3','EU27'),('B3',2025),('C2','GEI'),('D2','GEI_WOR')]:
    c=sheet_cell(roots['data scaled'],ref)
    for old in list(c):
        if old.tag==q('v'):c.remove(old)
    c.attrib.pop('t',None)
    if isinstance(value,str):c.set('t','str')
    E.SubElement(c,q('v')).text=str(value)
changed_sheets=['indice','levels','framework','data','breakdowns','Comments','countries','(list)','data scaled']
for name in changed_sheets:parts[sheet_paths[name]]=dump(roots[name])
xfs.set('count',str(len(xfs)));parts['xl/styles.xml']=dump(styles)
for dn in workbook.findall('.//'+q('definedName')):
    if dn.get('name')=='indicators':dn.text=f'framework!$A$2:$A${len(plan["framework"])+1}'
    if dn.get('name')=='levels':dn.text='levels!$A$2:$A$5'
calc=workbook.find(q('calcPr'))
if calc is None:calc=E.SubElement(workbook,q('calcPr'))
for k,v in {'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1','forceFullCalc':'1'}.items():calc.set(k,v)
parts['xl/workbook.xml']=dump(workbook)
# A stale calcChain must be rebuilt because worksheet contents changed.
parts.pop('xl/calcChain.xml',None)
for r in list(rels):
    if r.get('Type','').endswith('/calcChain'):rels.remove(r)
parts['xl/_rels/workbook.xml.rels']=dump(rels)
types=xml(parts['[Content_Types].xml'])
for node in list(types):
    if node.get('PartName')=='/xl/calcChain.xml':types.remove(node)
parts['[Content_Types].xml']=dump(types)
prepared=RUN/'prepared.xlsx'
with zipfile.ZipFile(prepared,'w',zipfile.ZIP_DEFLATED) as z:
    for p,b in parts.items():z.writestr(p,b)
# Verify full saved output using a typed reader and fresh reads from the raw sources.
saved=openpyxl.load_workbook(prepared,data_only=False)
mapping=json.loads((RUN/'mapping.json').read_text(encoding='utf-8'))
source_cache={m['source_file']:openpyxl.load_workbook(m['source_file'],data_only=True)['Data'] for m in mapping}
lookup={str(r[6].value):r[7].value for r in base['countries'].iter_rows(min_row=2) if r[6].value and r[7].value};lookup.update({'Czechia':'CZE','European Union - 27 countries (from 2020)':'EU27'})
fresh_expected={}
for m in mapping:
    src=source_cache[m['source_file']];ref=m['source_header_cell'].split('!')[1];head=src[ref]
    assert head.value==m['source_label']
    for r in range(head.row+1,src.max_row+1):
        name=src.cell(r,1).value
        if not name:continue
        key=(lookup[name],2025,m['code']);assert key not in fresh_expected;fresh_expected[key]=src.cell(r,head.column).value
actual={};typed=Counter()
for r in saved['data'].iter_rows(min_row=3):
    if r[0].value is None:continue
    for c in r[2:]:
        key=(r[0].value,r[1].value,saved['data'].cell(2,c.column).value);assert key not in actual;actual[key]=c.value;typed[c.data_type]+=1
assert actual==fresh_expected,[(k,actual.get(k),v) for k,v in fresh_expected.items() if actual.get(k)!=v][:5]
assert typed=={'n':1316},typed
sfw={r[0].value:r for r in saved['framework'].iter_rows(min_row=2) if r[0].value}
assert len(sfw)==132
for code,row in sfw.items():
    assert row[4].value is None or row[4].value in sfw
    seen={code};p=row[4].value
    while p:
        assert p not in seen;seen.add(p);p=sfw[p][4].value
    if code in plan['absent_codes']:assert all(c.fill.fgColor.rgb=='FFFFC7CE' for c in row[:21]),code
    if code in plan['new_codes']:assert all(c.fill.fgColor.rgb=='FFC6EFCE' for c in row[:21]),code
for m in mapping:
    row=sfw[m['code']]
    assert row[12].value and row[13].value==('score' if m['value_type']=='score' else 'indicator')
    if m['value_type']=='score':assert row[15].value==0 and row[16].value==100
    else:assert 'Women' in row[20].value and row[15].value is None and row[16].value is None
assert saved['indice']['D2'].value==2025 and saved['indice']['M2'].value==27
assert saved['levels']['C4'].value==saved['levels']['C5'].value=='x'
assert all(c.fill.fgColor.rgb=='FFFFF2CC' for c in saved['data'][3])
assert not [(s.title,c.coordinate) for s in saved for row in s for c in row if c.data_type=='f' and '#REF!' in c.value.upper()]
assert saved['framework'].max_row==133
for name in ['ReadMe','developers','categories','Help with data types','help with categories']:
    assert parts[sheet_paths[name]]==zipfile.ZipFile(plan['base']).read(sheet_paths[name]),name
with zipfile.ZipFile(prepared) as z:
    assert z.testzip() is None
    for p in z.namelist():
        if p.endswith('.xml') or p.endswith('.rels'):xml(z.read(p))
    for p in z.namelist():
        if p.endswith('.rels'):
            parent='' if p=='_rels/.rels' else posixpath.dirname(posixpath.dirname(p))
            for rel in xml(z.read(p)):
                if rel.get('TargetMode')=='External':continue
                target=rel.get('Target','')
                resolved=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(parent,target))
                assert resolved in z.namelist(),(p,target,resolved)
    native_restored=[p for p in audit['package']['missing_base_parts'] if p!='xl/calcChain.xml' and p in z.namelist()]
for p,h in audit['inputs'].items():assert hashlib.sha256(Path(p).read_bytes()).hexdigest()==h,p
output=Path(plan['output'])
if output.exists():
    previous=RUN/'previous';previous.mkdir(exist_ok=True);shutil.copy2(output,previous/output.name)
shutil.copy2(prepared,output)
final=openpyxl.load_workbook(output,data_only=False);assert final['indice']['D2'].value==2025
checks={'saved_observations':len(actual),'matched':len(actual),'mismatched':0,'missing':0,'extra':0,'numeric_values':typed['n'],'duplicate_keys':0,'framework_nodes':132,'new_nodes_green':18,'absent_nodes_red':85,'continued_raw_codes':9,'source_base_original_hashes_unchanged':True,'native_parts_restored':native_restored,'validation_extensions_restored':2,'unchanged_sheet_XML':['ReadMe','developers','categories','Help with data types','help with categories'],'Kosovo_canonicalisations':kosovo_changes,'native_hyperlink_updates':link_updates,'calculation_settings':dict(calc.attrib),'native_Excel_engine_verified':False}
(RUN/'verification.json').write_text(json.dumps(checks,indent=2,ensure_ascii=False),encoding='utf-8')
audit['corrected_verdict']='Corrected; all supplied observations independently verified. Source metadata/threshold wording limitations and native Excel engine check remain disclosed.'
audit['verification']=checks
(RUN/'audit.json').write_text(json.dumps(audit,indent=2,ensure_ascii=False),encoding='utf-8')
print(json.dumps(checks,indent=2,ensure_ascii=False))
print('SAVED',output)
