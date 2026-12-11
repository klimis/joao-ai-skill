"""Wrap Artifact Tool-authored edits in the original native template package."""
import copy,json,re,sys,zipfile,posixpath,math,shutil,hashlib,collections
from pathlib import Path
from lxml import etree as E
import openpyxl
from openpyxl.utils import get_column_letter as col
sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).resolve().parent;p=json.loads((RUN/'edit-plan.json').read_text(encoding='utf-8'));a=json.loads((RUN/'audit.json').read_text(encoding='utf-8'))
base=openpyxl.load_workbook(p['base'],data_only=False);authored=openpyxl.load_workbook(p['candidate'],data_only=False)
M='http://schemas.openxmlformats.org/spreadsheetml/2006/main';R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';q=lambda t:'{'+M+'}'+t
def parse(v):return E.fromstring(v)
def dump(v):return E.tostring(v,encoding='UTF-8',xml_declaration=True,standalone=True)
with zipfile.ZipFile(p['base']) as z:parts={name:z.read(name) for name in z.namelist()}
workbook=parse(parts['xl/workbook.xml']);relationships=parse(parts['xl/_rels/workbook.xml.rels']);targets={r.get('Id'):r.get('Target') for r in relationships}
paths={s.get('name'):posixpath.normpath(posixpath.join('xl',targets[s.get('{'+R+'}id')])) for s in workbook.find(q('sheets'))}
roots={name:parse(parts[part]) for name,part in paths.items()}
styles=parse(parts['xl/styles.xml']);xfs=styles.find(q('cellXfs'));style_cache={}
def wrapped_style(old):
    old=old or '0'
    if old not in style_cache:
        xf=copy.deepcopy(xfs[int(old)]);align=xf.find(q('alignment'))
        if align is None:align=E.SubElement(xf,q('alignment'))
        align.set('wrapText','1');align.set('vertical','center');xf.set('applyAlignment','1');xfs.append(xf);style_cache[old]=str(len(xfs)-1)
    return style_cache[old]
def set_value(c,value):
    for child in list(c):
        if child.tag in [q('f'),q('v'),q('is')]:c.remove(child)
    c.attrib.pop('t',None)
    if value is None:return
    if isinstance(value,str) and value.startswith('='):E.SubElement(c,q('f')).text=value[1:]
    elif isinstance(value,(int,float)):E.SubElement(c,q('v')).text=str(value)
    else:
        c.set('t','inlineStr');text=E.SubElement(E.SubElement(c,q('is')),q('t'));text.text=str(value)
        if '\n' in str(value) or str(value)!=str(value).strip():text.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
def get_cell(root,ref):
    sd=root.find(q('sheetData'));number=int(re.search(r'\d+',ref)[0]);row=next((v for v in sd if int(v.get('r'))==number),None)
    if row is None:
        row=E.SubElement(sd,q('row'),r=str(number));sd[:]=sorted(sd,key=lambda r:int(r.get('r')))
    c=next((v for v in row if v.get('r')==ref),None)
    if c is None:
        c=E.SubElement(row,q('c'),r=ref);row[:]=sorted(row,key=lambda v:openpyxl.utils.column_index_from_string(re.sub(r'\d','',v.get('r'))))
    return c
def put(name,ref,value):set_value(get_cell(roots[name],ref),value)
def width(root,index,size):
    cols=root.find(q('cols'))
    if cols is None:
        cols=E.Element(q('cols'));root.insert(list(root).index(root.find(q('sheetData'))),cols)
    for node in list(cols):
        lo,hi=int(node.get('min')),int(node.get('max'))
        if lo<=index<=hi:
            where=list(cols).index(node);cols.remove(node)
            if lo<index:
                left=copy.deepcopy(node);left.set('max',str(index-1));cols.insert(where,left);where+=1
            if hi>index:
                right=copy.deepcopy(node);right.set('min',str(index+1));cols.insert(where,right)
    E.SubElement(cols,q('col'),min=str(index),max=str(index),width=str(size),customWidth='1');cols[:]=sorted(cols,key=lambda c:int(c.get('min')))
def table(name,matrix,start_row,row_templates,template_for):
    root=roots[name];sd=root.find(q('sheetData'))
    for row in list(sd):
        if int(row.get('r'))>=start_row:sd.remove(row)
    for i,values in enumerate(matrix,start_row):
        sample=copy.deepcopy(row_templates[template_for(i,values)]);sample.set('r',str(i));sample.attrib.pop('spans',None)
        old={re.sub(r'\d','',c.get('r')):c for c in sample}
        for node in list(sample):sample.remove(node)
        for j,value in enumerate(values,1):
            actual=authored[name].cell(i,j).value;assert actual==value,(name,i,j,actual,value)
            c=copy.deepcopy(old.get(col(j),old.get('C',E.Element(q('c')))));c.set('r',f'{col(j)}{i}');set_value(c,actual)
            if name=='framework' and j==21:c.set('s',wrapped_style(c.get('s')))
            if name=='data' and i==2:c.set('s',wrapped_style(c.get('s')))
            sample.append(c)
        if name=='data' and i==2:sample.set('ht','30');sample.set('customHeight','1')
        sd.append(sample)
    root.find(q('dimension')).set('ref',f'A1:{col(len(matrix[0]))}{start_row+len(matrix)-1}')
frows={int(r.get('r')):copy.deepcopy(r) for r in roots['framework'].find(q('sheetData'))};code_row={base['framework'].cell(r,1).value:r for r in range(2,39)}
table('framework',p['framework'],2,frows,lambda i,values:code_row[values[0]])
width(roots['framework'],1,18);width(roots['framework'],21,38)
drows={int(r.get('r')):copy.deepcopy(r) for r in roots['data'].find(q('sheetData'))}
table('data',p['data'],2,drows,lambda i,v:2 if i==2 else 3)
for j in range(3,39):width(roots['data'],j,15)
for name,edits in p['edits'].items():
    for ref,expected in edits.items():
        # Artifact Tool leaves an empty '=' formula when clearing imported malformed formulas.
        # Remove that formula explicitly in the native XML layer, then verify the saved workbook.
        if expected is None:assert authored[name][ref].value in [None,'='],(name,ref)
        else:assert authored[name][ref].value==expected,(name,ref,authored[name][ref].value,expected)
        put(name,ref,expected)
put('countries','M2',authored['countries']['M2'].value)
alias_changes=[]
for name in ['countries','(list)']:
    for row in base[name]:
        for cell in row:
            if isinstance(cell.value,str) and cell.value.upper() in ['XXK','XKK','XKX']:
                put(name,cell.coordinate,'XKX')
                if cell.value!='XKX':alias_changes.append([name,cell.coordinate,cell.value,'XKX'])
if 'xl/sharedStrings.xml' in parts:
    pool=parse(parts['xl/sharedStrings.xml'])
    for t in pool.findall('.//'+q('t')):
        if t.text and t.text.upper() in ['XXK','XKK','XKX']:t.text='XKX'
    parts['xl/sharedStrings.xml']=dump(pool)
comments=roots['Comments'];sd=comments.find(q('sheetData'))
for row in list(sd):
    if int(row.get('r'))>=3:sd.remove(row)
merges=comments.find(q('mergeCells'))
if merges is None:
    merges=E.Element(q('mergeCells'));comments.insert(list(comments).index(sd)+1,merges)
for node in list(merges):
    if int(re.search(r'\d+',node.get('ref'))[0])>=3:merges.remove(node)
for i,entry in enumerate(p['comments'],4):
    value=authored['Comments'].cell(i,1).value;assert value==entry[0]
    c=get_cell(comments,f'A{i}');set_value(c,value);c.set('s',wrapped_style(get_cell(comments,'A2').get('s')))
    row=c.getparent();row.set('ht',str(15*math.ceil(len(value)/75)+10));row.set('customHeight','1');E.SubElement(merges,q('mergeCell'),ref=f'A{i}:H{i}')
merges.set('count',str(len(merges)));comments.find(q('dimension')).set('ref',f'A1:S{len(p["comments"])+3}')
for ref,value in [('A3','AFG'),('B3',2025),('C2',p['data'][0][2]),('D2',p['data'][0][3])]:
    c=get_cell(roots['data scaled'],ref)
    for v in list(c):
        if v.tag==q('v'):c.remove(v)
    c.attrib.pop('t',None)
    if isinstance(value,str):c.set('t','str')
    E.SubElement(c,q('v')).text=str(value)
hyperlink_updates=[]
for name in ['indice']:
    part=paths[name];rp=posixpath.join(posixpath.dirname(part),'_rels',posixpath.basename(part)+'.rels')
    if rp in parts:
        rel=parse(parts[rp]);by_id={r.get('Id'):r for r in rel}
        for node in roots[name].findall('.//'+q('hyperlink')):
            ref=node.get('ref');rid=node.get('{'+R+'}id');v=authored[name][ref].value
            if rid in by_id and isinstance(v,str) and v.startswith('http'):
                by_id[rid].set('Target',v);hyperlink_updates.append([name,ref,v])
        parts[rp]=dump(rel)
changed=['framework','data','indice','levels','Comments','countries','(list)','data scaled']
for name in changed:parts[paths[name]]=dump(roots[name])
xfs.set('count',str(len(xfs)));parts['xl/styles.xml']=dump(styles)
for name in workbook.findall('.//'+q('definedName')):
    if name.get('name')=='indicators':name.text='framework!$A$2:$A$38'
    if name.get('name')=='levels':name.text='levels!$A$2:$A$5'
calc=workbook.find(q('calcPr'))
if calc is None:calc=E.SubElement(workbook,q('calcPr'))
for key,val in {'calcMode':'autoNoTable','iterate':'1','iterateCount':'100','iterateDelta':'0.001','fullCalcOnLoad':'1','forceFullCalc':'1'}.items():calc.set(key,val)
parts['xl/workbook.xml']=dump(workbook)
if 'xl/calcChain.xml' in parts:
    parts.pop('xl/calcChain.xml')
    for rel in list(relationships):
        if rel.get('Type','').endswith('/calcChain'):relationships.remove(rel)
    parts['xl/_rels/workbook.xml.rels']=dump(relationships)
    ct=parse(parts['[Content_Types].xml'])
    for node in list(ct):
        if node.get('PartName')=='/xl/calcChain.xml':ct.remove(node)
    parts['[Content_Types].xml']=dump(ct)
prepared=RUN/'prepared.xlsx'
with zipfile.ZipFile(prepared,'w',zipfile.ZIP_DEFLATED) as z:
    for name,value in parts.items():z.writestr(name,value)
with zipfile.ZipFile(prepared) as z:
    assert z.testzip() is None
    for part in z.namelist():
        if part.endswith('.xml') or part.endswith('.rels'):parse(z.read(part))
    for part in z.namelist():
        if not part.endswith('.rels'):continue
        parent='' if part=='_rels/.rels' else posixpath.dirname(posixpath.dirname(part))
        for rel in parse(z.read(part)):
            if rel.get('TargetMode')=='External':continue
            target=rel.get('Target','');dest=posixpath.normpath('/'+posixpath.join(parent,target)).lstrip('/')
            assert dest in z.namelist(),(part,target,dest)
output=Path(p['output'])
if output.exists():
    previous=RUN/'previous';previous.mkdir(exist_ok=True);shutil.copy2(output,previous/output.name)
shutil.copy2(prepared,output)
(RUN/'package-preservation.json').write_text(json.dumps({'unchanged_source_hashes':{file:hashlib.sha256(Path(file).read_bytes()).hexdigest()==h for file,h in a['inputs'].items()},'base_native_package_parts':len(parts),'Kosovo_canonicalisations':alias_changes,'hyperlink_updates':hyperlink_updates,'unchanged_sheet_xml':[name for name in paths if name not in changed],'calculation_settings':dict(calc.attrib)},indent=2),encoding='utf-8')
print('Saved native-preserved workbook:',output)
