"""Verify the code migration preserved every non-code value and score."""
from collections import Counter
from copy import copy
from pathlib import Path
import json
import re
import warnings
import zipfile
import openpyxl
warnings.filterwarnings('ignore',category=UserWarning,module='openpyxl')
root=Path(__file__).resolve().parents[1]
before=root/'tests'/'code-rename-before.xlsx'
after=Path(json.loads((root/'prepared.json').read_text(encoding='utf-8'))['Output'])
old=openpyxl.load_workbook(before,data_only=False)
new=openpyxl.load_workbook(after,data_only=False)
pattern=re.compile(r'^SSI(?:_[A-Z0-9_]+)?$')
code_sheets={'indice','framework','data','categories','Comments'}
changes=[]; unchanged_scores=0
assert old.sheetnames==new.sheetnames
for sheet in old:
    target=new[sheet.title]
    assert sheet.max_row==target.max_row and sheet.max_column==target.max_column
    assert [str(r) for r in sheet.merged_cells.ranges]==[str(r) for r in target.merged_cells.ranges]
    for row in sheet:
        for cell in row:
            other=target[cell.coordinate]
            value=cell.value
            expected='STSCI'+value[3:] if sheet.title in code_sheets and isinstance(value,str) and pattern.fullmatch(value) else value
            if sheet.title=='Comments' and cell.coordinate=='A3':
                expected=value.replace('published abbreviation SSI','project code STSCI')
            assert other.value==expected,(sheet.title,cell.coordinate,value,other.value,expected)
            assert other.data_type==cell.data_type
            for attr in ['font','fill','border','alignment','protection']:
                assert copy(getattr(cell,attr))==copy(getattr(other,attr)),(sheet.title,cell.coordinate,attr)
            assert cell.number_format==other.number_format
            if value!=expected: changes.append({'Sheet':sheet.title,'Cell':cell.coordinate,'Before':value,'After':expected})
            if sheet.title=='data' and cell.row>=3 and cell.column>=3 and isinstance(value,(int,float)): unchanged_scores+=1
    for r,dimension in sheet.row_dimensions.items():
        assert dimension.height==target.row_dimensions[r].height,(sheet.title,r,'row height')
    for c,dimension in sheet.column_dimensions.items():
        assert dimension.width==target.column_dimensions[c].width,(sheet.title,c,'column width')
    for row in target:
        for c in row:
            if target.title in code_sheets:
                assert not(isinstance(c.value,str) and pattern.fullmatch(c.value)),(sheet.title,c.coordinate,'Old index code remains')
assert unchanged_scores==2856
assert Counter(c['Sheet'] for c in changes)=={'indice':1,'categories':1,'framework':105,'data':17,'Comments':1}
q='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
with zipfile.ZipFile(before) as b,zipfile.ZipFile(after) as a:
    assert set(b.namelist())==set(a.namelist())
    changed_parts=[name for name in b.namelist() if b.read(name)!=a.read(name)]
    assert set(changed_parts)=={'xl/worksheets/sheet2.xml','xl/worksheets/sheet4.xml','xl/worksheets/sheet6.xml','xl/worksheets/sheet7.xml','xl/worksheets/sheet14.xml'},changed_parts
report={'CodesRenamed':124,'ExplanatoryCellsUpdated':1,'ScoresUnchanged':unchanged_scores,'ChangesBySheet':dict(Counter(c['Sheet'] for c in changes)),'ChangedWorkbookParts':changed_parts,'AllOtherValuesAndFormats':'unchanged','OldIndexCodesRemaining':0,'UnrelatedLookupPreserved':'(list)!G138 = SSI identifies the separate developer SolAbility Sustainable Intelligence.','Changes':changes}
(root/'tests'/'code-rename-validation.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({k:v for k,v in report.items() if k!='Changes'},indent=2))
