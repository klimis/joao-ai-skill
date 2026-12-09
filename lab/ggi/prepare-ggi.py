"""Inspect the GGI pair and prepare typed matrices; never modify inputs."""
import csv, json, math, hashlib
from pathlib import Path
from collections import Counter, defaultdict
import openpyxl

p=Path(__file__).parent
base=next(x for x in p.glob('*.xlsx') if '_newversion' not in x.stem)
w=openpyxl.load_workbook(base, data_only=False)
defs=list(csv.DictReader((p/'indicator_definition.csv').open(encoding='utf-8-sig',newline='')))
meta={x['Indicator']:x for x in defs}
assert len(meta)==len(defs)==48
fw=[list(r) for r in w['framework'].iter_rows(min_row=1,max_row=70,max_col=24,values_only=True)]
codes=[r[0] for r in fw[1:]]
assert len(set(codes))==len(codes) and set(meta)<=set(codes)
records={}; flags=Counter(); values={}; provenance=[]; countries={}
for line,r in enumerate(csv.DictReader((p/'indicator_data_small.csv').open(encoding='utf-8-sig',newline='')),2):
    k=(r['ISO'],int(r['Year']),r['Indicator'])
    assert k not in values and k[2] in meta
    val=float(r['Value']); assert math.isfinite(val)
    values[k]=val
    records.setdefault(k[:2],{})[k[2]]=val
    flags[(r['Imputed'],r['Corrected'])]+=1
    countries[r['ISO']]=r['Country']
    provenance.append([line,*k,r['Value'],r['Imputed'],r['Corrected']])
lookup={r[3] for r in w['countries'].iter_rows(values_only=True) if len(r)>3}
unknown=sorted(set(countries)-lookup)
represented=set(meta)|{m['Category'] for m in defs}
represented|={r[0] for r in fw[1:] if r[3]=='Dimension' and r[1] in {m['Dimension'] for m in defs}}
missing=[c for c in codes if c not in represented]
changes=[]
for r in fw[1:]:
    if r[0] not in meta: continue
    m=meta[r[0]]
    assert m['Category']==r[4]
    dimension=next(x for x in fw[1:] if x[0]==r[4])[4]
    assert next(x for x in fw[1:] if x[0]==dimension)[1].lower()==m['Dimension'].lower()
    before=list(r)
    # Description is the source measure label. Definition documents target choice,
    # not a substantive definition, so preserve it in Footnotes explicitly labelled.
    r[1]=m['display_name'].removeprefix(m['Indicator']+':').strip()
    r[2]=m['Description'].strip()
    r[10]=m['URL'].strip()
    r[11]=1 if m['Impact']=='positive' else -1
    r[13]=m['Unit'].strip(); r[14]=m['Unit'].strip()
    r[15]=max(k[1] for k in values if k[2]==r[0])
    r[16]='indicator'; r[17]=None; r[18]=None; r[19]=None
    target='Target basis: '+ ' '.join(m['Definition'].split())
    for label in ['Target 1','Target 2']:
        if m[label]: target+='; '+label+': '+m[label]
    r[23]=target
    changes.append({'code':r[0],'source':m,'before':before,'after':r})
data=[['The years are the observation years supplied in indicator_data_small.csv. Values are raw indicators, not aggregate GGI scores.']+ [None]*70,['unit code','year']+codes]
for iso,year in sorted(records,key=lambda k:(-k[1],k[0])):
    data.append([iso,year]+[records[(iso,year)].get(c,'n/a') for c in codes])
note='Raw indicator time series from indicator_data_small.csv, with metadata from indicator_definition.csv. No normalization or aggregation applied. Year denotes observation year. Aggregate scores are not supplied and remain n/a. All imputed and corrected observations are retained as supplied.'
comments=[['GGI conversion: '+note],['The GGI root highlighted red is absent from both source files, not evidence of methodological removal. Four dimensions and 16 pillars are represented in definition metadata and retained without absence highlighting. All 21 aggregate data columns have n/a because no aggregate values are supplied.'],['Source flags retained in the conversion audit: '+str(dict(flags))],['Codes absent from template country lookup, retained verbatim and highlighted yellow: '+', '.join(unknown)],['The retained data scaled sheet contains pre-existing invalid reference formulas and is outside this raw-data conversion.']]
payload={'base':base.name,'framework':fw,'data':data,'missing':missing,'unknown':unknown,'comments':comments,'methodNote':note}
(p/'tests').mkdir(exist_ok=True)
(p/'tests'/'prepared.json').write_text(json.dumps(payload,ensure_ascii=False),encoding='utf-8')
(p/'mapping.json').write_text(json.dumps({'BaseFile':base.name,'SourceFile':'indicator_data_small.csv','MetadataFile':'indicator_definition.csv','Guide':None,'JoinKey':'Indicator','DataColumns':codes,'Components':changes,'Notes':[note,'All selected levels retained in data. No missing aggregate values backfilled.','Description -> name/description; Unit -> explorer_unit/info_unit; Impact -> direction; Definition and targets -> Footnotes.','Stable published codes and matching Category/Dimension support identity.','Source flags are not breakdowns.']},ensure_ascii=False,indent=2),encoding='utf-8')
with (p/'tests'/'source-audit.csv').open('w',newline='',encoding='utf-8') as f:
    wr=csv.writer(f); wr.writerow(['source_record','ISO','Year','Indicator','Value','Imputed','Corrected']); wr.writerows(provenance)
report={'source_observations':len(values),'country_year_rows':len(records),'countries':len(countries),'years':sorted({k[1] for k in values}),'indicators':len(meta),'new_components':0,'missing_components':missing,'unknown_country_codes':{k:countries[k] for k in unknown},'flag_counts':{str(k):v for k,v in flags.items()},'input_sha256':{f.name:hashlib.sha256(f.read_bytes()).hexdigest() for f in [base,p/'indicator_data_small.csv',p/'indicator_definition.csv']},'guide':None,'notes':comments}
(p/'conversion.report.json').write_text(json.dumps(report,indent=2),encoding='utf-8')
print(json.dumps({k:v for k,v in report.items() if k not in ['years','input_sha256','notes']}))
