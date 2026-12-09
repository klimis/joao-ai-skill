"""Read-only inspection of the supplied STSCI workbook."""
from collections import Counter, defaultdict
from pathlib import Path
import hashlib
import json
import openpyxl

root=Path(__file__).resolve().parent
source=next(p for p in root.glob('*.xlsx') if 'source' in p.name.lower() and '_newversion' not in p.name)
book=openpyxl.load_workbook(source,data_only=True)
formulas=openpyxl.load_workbook(source,data_only=False)
profile={'Source':source.name,'SHA256':hashlib.sha256(source.read_bytes()).hexdigest(),'Guides':[],'Sheets':[]}
for sheet in book:
    nonempty=[row for row in sheet if any(c.value is not None for c in row)]
    item={'Name':sheet.title,'Dimension':sheet.calculate_dimension(),'NonemptyRows':len(nonempty),'MergedRanges':[str(r) for r in sheet.merged_cells.ranges],'FormulaCount':sum(c.data_type=='f' for row in formulas[sheet.title] for c in row),'HiddenRows':[r for r,d in sheet.row_dimensions.items() if d.hidden],'HiddenColumns':[c for c,d in sheet.column_dimensions.items() if d.hidden]}
    if sheet.title=='Info':
        item['Rows']=[{'Row':r[0].row,'Values':[c.value for c in r]} for r in nonempty]
    elif sheet.title=='Database':
        item['Headers']=[c.value for c in sheet[1]]
        records=[dict(zip(item['Headers'],[c.value for c in row]),_row=row[0].row) for row in nonempty[1:]]
        item['Countries']=sorted({(r['Country code'],r['Country'],r['Country group']) for r in records})
        item['Years']=sorted({r['Year'] for r in records})
        item['CountryGroupCounts']=dict(Counter(r['Country group'] for r in records))
        item['Components']=[]
        groups=defaultdict(list)
        for r in records: groups[(str(r['Indicator number']),str(r['Indicator name']))].append(r)
        for (code,name),rows in groups.items():
            component={'Code':code,'Name':name,'Rows':len(rows),'Countries':len({r['Country code'] for r in rows}),'Years':sorted({r['Year'] for r in rows}),'GroupCounts':dict(Counter(r['Country group'] for r in rows)),'Sample':rows[0],'NumericCounts':{},'Ranges':{}}
            for col in ['Value','Value relative to base year','Value relative to current year','Raw data']:
                nums=[r[col] for r in rows if isinstance(r[col],(int,float)) and not isinstance(r[col],bool)]
                component['NumericCounts'][col]=len(nums)
                component['Ranges'][col]=[min(nums),max(nums)] if nums else None
            item['Components'].append(component)
        item['DuplicateKeys']=[{'Key':k,'Count':count} for k,count in Counter((r['Country code'],r['Year'],str(r['Indicator number']),r['Indicator name']) for r in records).items() if count>1]
        item['IndicatorNumbersWithMultipleNames']={code:sorted({r['Indicator name'] for r in records if str(r['Indicator number'])==code}) for code in sorted({str(r['Indicator number']) for r in records}) if len({r['Indicator name'] for r in records if str(r['Indicator number'])==code})>1}
        item['OtherColumns']={col:dict(Counter(str(r[col]) for r in records)) for col in ['Flag','SSI performance group','Indicator performance group','Numerator name']}
    profile['Sheets'].append(item)
(root/'inspection.json').write_text(json.dumps(profile,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
for sheet in profile['Sheets']:
    display=dict(sheet)
    display.pop('OtherColumns',None)
    if sheet['Name']=='Database':
        display['Components']=[{key:c[key] for key in ['Code','Name','Rows','NumericCounts']} for c in sheet['Components']]
    print(json.dumps(display,ensure_ascii=False,indent=2,default=str))
