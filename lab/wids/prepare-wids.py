import json
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter

d=Path(__file__).resolve().parent
base_name='data-hub_index_scoreboard_template_Women in Digital Scoreboard 2024.xlsx'
source_name='Women in Digital Index source.xlsx'
b=openpyxl.load_workbook(d/base_name,read_only=True,data_only=True)
s=openpyxl.load_workbook(d/source_name,read_only=True,data_only=True)
try:
    countries={str(r[6]).strip():r[3] for r in list(b['countries'].values)[1:] if r[6] and r[3]}
    countries.update({'Czechia':'CZE','United States of America':'USA','EU Average':'EU27'})
    dimensions=[('STEM','STEM Education'),('ICT','ICT Education'),('DE','Digital Employment'),('LEAD','Leadership'),('ENV','Enabling Environment')]
    source_rows=list(s.active.values)
    assert list(source_rows[1][2:])==[name+' Score' for _,name in dimensions]+['Final Score']
    records=[];footnotes=[];seen=set()
    for number,r in enumerate(source_rows[2:],3):
        if not any(v is not None for v in r):continue
        assert r[0]==2025
        raw=r[1];country=raw.rstrip('* ').strip()
        assert country in countries,country
        code=countries[country];assert code not in seen;seen.add(code)
        values=[r[7],*r[2:7]]
        assert all(v is None or isinstance(v,(float,int)) and 0<=v<=100 for v in values)
        records.append({'sourceRow':number,'sourceCountry':raw,'country':code,'year':2025,'values':['n/a' if v is None else v for v in values]})
        if '*' in raw:footnotes.append({'country':code,'sourceLabel':raw})
    old=list(b['framework'].values)
    root=list(old[1][:21]);root[2]='The 2026 edition uses five dimensions: STEM Education, ICT Education, Digital Employment, Leadership, and Enabling Environment. Source data year: 2025.'
    root[20]='Edition 2026; source data year 2025. Overall source field: Final Score.'
    framework=[root]
    for i,(code,name) in enumerate(dimensions,1):
        row=[None]*21
        for col,value in {0:code,1:name,3:'Dimension',4:'WIDS',5:i,9:source_name,10:1,13:'score',15:0,16:100,20:'Edition 2026; source data year 2025. New level-2 component specified in guide.txt.'}.items():row[col]=value
        framework.append(row)
    plan={'base':base_name,'source':source_name,'guide':'guide.txt','edition':2026,'dataYear':2025,'codes':['WIDS']+[c for c,n in dimensions],'framework':framework,'records':records,'footnotes':footnotes,'removedCodes':[r[0] for r in old[2:] if r[0]],'header':list(old[0][:21]),'countryCount':len(seen-{'EU27'}),'missingValues':sum(v=='n/a' for r in records for v in r['values'])}
    (d/'conversion-plan.json').write_text(json.dumps(plan,indent=2),encoding='utf-8')
    print(json.dumps({'rows':len(records),'countries':plan['countryCount'],'removed':len(plan['removedCodes']),'new':5,'missingScores':plan['missingValues'],'sourceFootnotes':footnotes},indent=2))
finally:b.close();s.close()
