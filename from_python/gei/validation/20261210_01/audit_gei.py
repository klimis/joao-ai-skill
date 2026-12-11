import json,sys,re,hashlib,zipfile,collections
from pathlib import Path
import openpyxl
from openpyxl.utils import get_column_letter as col
sys.stdout.reconfigure(encoding='utf-8')
ROOT=Path(__file__).resolve().parents[2]; RUN=Path(__file__).resolve().parent
BASE=next((ROOT/'base').glob('*.xlsx')); EXPORT=next(p for p in ROOT.glob('*.xlsx') if '_newversion' not in p.stem)
SCORES=ROOT/'source'/'Gender Equality__index_scores.xlsx'; RAW=ROOT/'source'/'Gender Equality  Indicators.xlsx'
wb=openpyxl.load_workbook(EXPORT,data_only=False); base=openpyxl.load_workbook(BASE,data_only=False)
scores=openpyxl.load_workbook(SCORES,data_only=True)['Data']; raw=openpyxl.load_workbook(RAW,data_only=True)['Data']
issues=[]
def issue(id,severity,scope,actual,expected,evidence,status='fixed',category='converter error'):
    issues.append(dict(id=id,severity=severity,scope=scope,actual=actual,expected=expected,evidence=evidence,status=status,category=category))
score_codes=['GEI','GEI_WOR','GEI_WOR_PAR','GEI_WOR_SQW','GEI_MON','GEI_MON_FIR','GEI_MON_ECS','GEI_KNO','GEI_KNO_AAP','GEI_KNO_SEG','GEI_TIM','GEI_TIM_CAT','GEI_TIM_SOA','GEI_POW','GEI_POW_POL','GEI_POW_ECO','GEI_POW_SOC','GEI_HEA','GEI_HEA_STA','GEI_HEA_BEH']
# Independently matched country identities from the template lookup, never row order.
country={str(r[6].value):r[7].value for r in base['countries'].iter_rows(min_row=2) if r[6].value and r[7].value}
country.update({'European Union - 27 countries (from 2020)':'EU27','Czechia':'CZE'})
assert raw['B14'].value==scores['B14'].value=='2025' and raw['B15'].value=='Women'
year=2025
original_fw={r[0].value:[c.value for c in r[:21]] for r in wb['framework'].iter_rows(min_row=2) if r[0].value}
base_fw={r[0].value:[c.value for c in r[:21]] for r in base['framework'].iter_rows(min_row=2) if r[0].value}
original_raw=[code for code,row in original_fw.items() if row[3]=='Indicator']
assert len(original_raw)==27
# Retain base identifiers only for supported continuous definitions, not matching ordinal suffixes.
reuse={2:'GEI_WOR_PAR_2W',19:'GEI_POW_POL_17W',20:'GEI_POW_POL_18W',21:'GEI_POW_POL_19W',22:'GEI_POW_ECO_20W',23:'GEI_POW_SOC_24W',24:'GEI_HEA_STA_25W',26:'GEI_HEA_BEH_28W',27:'GEI_HEA_BEH_29W'}
raw_codes=[reuse.get(i,original_raw[i-1]) for i in range(1,28)]
parents=['GEI_WOR_PAR']*2+['GEI_WOR_SQW']*3+['GEI_MON_FIR']*2+['GEI_MON_ECS']*2+['GEI_KNO_AAP']*2+['GEI_KNO_SEG']*2+['GEI_TIM_CAT']*3+['GEI_TIM_SOA']*2+['GEI_POW_POL']*3+['GEI_POW_ECO','GEI_POW_SOC']+['GEI_HEA_STA']*2+['GEI_HEA_BEH']*2
units=[
 '% of women aged 15-89 in full-time-equivalent employment',
 'years of expected labour-market activity from age 15 (women)',
 '% of ICT specialists aged 15-74 who are women',
 '% of managers aged 15-74 who are women',
 '% of employed women aged 16+ receiving low pay',
 'PPS per year (median earnings of employed women aged 18-64)',
 "% of men's average pension: gap between men and women aged 65+",
 "% of partner's annual earnings (median ratio for women aged 18-64)",
 '% of employed women aged 16+ in single or single-parent households at risk of poverty',
 '% of women aged 30-34 with tertiary education',
 '% of women aged 25-34 with initial vocational education and training qualifications',
 '% of tertiary graduates in education, health/welfare, humanities/arts who are women',
 '% of tertiary graduates in science, technology, engineering and mathematics who are women',
 '% of women aged 16-74 providing childcare to their own children aged 0-11 for more than 35 hours/week',
 '% of women long-term carers aged 45-64 providing care for more than 20 hours/week',
 '% of women aged 16-74 doing housework every day',
 '% of women aged 16-74 meeting the weekly leisure-activity threshold (excluding sports)',
 '% of women aged 16-74 taking part in voluntary, charitable or political activities at least weekly',
 '% of government ministers who are women',
 '% of national parliament members who are women',
 '% of regional assembly members who are women (local representatives where applicable)',
 '% of largest quoted-company board members who are women',
 '% of top decision-body members of the 10 most popular national Olympic sports organisations who are women',
 '% of women aged 16+ reporting good or very good health',
 '% of remaining life expectancy at age 65 expected to be healthy (women)',
 '% of women aged 16+ who neither smoke nor engage in heavy episodic drinking',
 '% of women aged 16+ meeting the physical activity and/or fruit and vegetable consumption criteria',
]
expected={}; evidence={}; duplicate=[]; mapping=[]
for sheet,hr,first,code_list,kind in [(scores,16,17,score_codes,'score'),(raw,17,18,raw_codes,'raw')]:
    for j,code in enumerate(code_list,2):
        mapping.append({'code':code,'original_export_code': code if kind=='score' else original_raw[j-2], 'source_file':str(SCORES if kind=='score' else RAW),'source_header_cell':f'Data!{col(j)}{hr}','source_label':sheet.cell(hr,j).value,'role':'aggregate' if kind=='score' else 'base indicator','value_type':kind,'scale':'0-100' if kind=='score' else None,'unit':None if kind=='score' else units[j-2],'sex':None if kind=='score' else 'Women (source filter)','fallback':False,'identity_evidence': 'Published source role and label matched to base code' if code in base_fw else 'New 2025 definition; no proven equivalent in the old base. Retain the current export identifier.'})
        for r in range(first,sheet.max_row+1):
            label=sheet.cell(r,1).value
            if label is None: continue
            assert label in country,label
            key=(country[label],year,code)
            if key in expected: duplicate.append(key)
            expected[key]=sheet.cell(r,j).value
            evidence[key]=f'{(SCORES if kind=="score" else RAW).name}:Data!{col(j)}{r}'
assert not duplicate
actual={}; actual_cells={}; actual_types=collections.Counter(); data=wb['data']; orig_to_final=dict(zip(original_raw,raw_codes))
for r in range(3,data.max_row+1):
    entity=data.cell(r,1).value
    if entity is None: continue
    for j in range(3,data.max_column+1):
        code=data.cell(2,j).value
        if code is None: continue
        code=orig_to_final.get(code,code)
        key=(entity,data.cell(r,2).value,code)
        assert key not in actual,key
        actual[key]=data.cell(r,j).value; actual_cells[key]=data.cell(r,j).coordinate
        actual_types[data.cell(r,j).data_type]+=1
comparison=[]; counts=collections.Counter()
for key in sorted(set(expected)|set(actual)):
    status='missing' if key not in actual else 'extra' if key not in expected else 'matched' if actual[key]==expected[key] else 'mismatched'
    counts[status]+=1
    comparison.append(dict(entity=key[0],year=key[1],code=key[2],status=status,actual=actual.get(key),expected=expected.get(key),export_cell=actual_cells.get(key),source_cell=evidence.get(key)))
bad=[r for r in comparison if r['status']=='mismatched']
issue('GEI-001','critical',{'sheet':'data','range':'E3:T30','affected_values':len(bad),'affected_series':len({r['code'] for r in bad})},'Score values were copied in source order below headers reordered by framework level.','Match each score column to its source header and code.',{'examples':bad[:4],'all_cells':'value-comparison.json'})
issue('GEI-002','error','indice!D2',wb['indice']['D2'].value,2025,'Both source Data!B14 cells specify 2025; extraction date 2026 is not a release year.')
missing_base=sorted(set(base_fw)-set(original_fw))
active=set(score_codes+raw_codes); absent=sorted(set(base_fw)-active); new=sorted(active-set(base_fw))
issue('GEI-003','error',{'sheet':'framework','missing_base_codes':len(missing_base),'continued_raw_codes_restored':len(reuse),'absent_base_nodes_restored_red':len(absent)},'94 base framework identifiers disappeared rather than preserving continued identities or absent components.','Retain the 9 supported continuing raw identifiers and preserve 85 absent base nodes in red. New definitions remain separate and green.',{'missing_codes':missing_base,'retained_aliases':orig_to_final,'absent_codes':absent,'new_codes':new})
issue('GEI-004','error',{'sheet':'framework/data','raw_indicators':27,'observations':756},'Source sex filter Women is absent from raw series identity and descriptions.','Make female scope explicit in raw indicator names and footnotes. Do not invent male or total values.','Gender Equality  Indicators.xlsx:Data!A15:B15. Retain supported W codes and explicitly label the other raw series.')
issue('GEI-005','error','levels!C4:C5',[wb['levels']['C4'].value,wb['levels']['C5'].value],['x','x'],'Both source titles and headings establish 13 subdomains and 27 raw indicators, all already present in data.')
issue('GEI-006','error',{'sheet':'framework','raw_unit_cells':27},'All 27 raw explorer_unit metadata fields are empty.','Populate each indicator-specific raw unit and population/sex scope; preserve raw values and clear score-scale fields for raw series.','Raw source Data!B17:AB17; EIGE 2025 report Annex 1 pp.129-134. Median earnings is annual PPS, not a percent or a monthly amount.')
issue('GEI-007','error','framework!E44 (original)',original_fw['GEI_POW_ECO_23'][4],'GEI_POW_SOC','EIGE 2025 report Annex 1: indicator 23 (sports organisations) belongs to social power, not economic power. Restore GEI_POW_SOC_24W.')
issue('GEI-008','error',{'sheet':'framework','aggregate_descriptions':20},'Descriptions retain the old 1-100 scale and obsolete concepts, despite numeric bounds 0-100.','Use current 2025 definitions and state the 0-100 score scale in each active aggregate description and unit.','EIGE 2025 official release confirms the revised 0-100 scale; Annex 1 confirms revised component definitions.')
issue('GEI-009','warning','data!A3:AW3 (EU27)', 'EU27 is retained without the template-required non-ISO highlighting/comment.','Retain EU27 as the published aggregate, mark its data row yellow and explain it in Comments.','Source region is European Union - 27 countries (from 2020); base ReadMe!D17 permits non-ISO entities with yellow row highlighting and Comments.')
# Broken legacy formulas are a base defect, outside the imported data. Clear the unusable obsolete example, retaining its tab/instructions.
bad_formulas=[c.coordinate for row in wb['data scaled'] for c in row if c.data_type=='f' and '#REF!' in c.value.upper()]
issue('GEI-010','warning',{'sheet':'data scaled','cells':bad_formulas},'Two obsolete scaling example formulas contain #REF! and are inherited from the base.','Clear only the two broken formulas; keep the unused legacy scaling sheet and its instructions. No scaling is performed.', 'Base and original export data scaled!C3:D3.',category='inherited base defect')
bad_names=[]
for name,dn in wb.defined_names.items():
    if '#REF!' in dn.attr_text.upper(): bad_names.append(name)
issue('GEI-011','warning',{'source':'both Data!B3 and B4'},'Last updated is 30.04.2021, while Time is 2025 and extraction is 21.08.2026.','Use the explicit Time=2025 filter; preserve the contradictory source metadata and disclose it.','Both supplied sources have the same timestamp inconsistency.',status='unresolved',category='source limitation')
issue('GEI-012','warning','source raw Data!G17 and R17','Median earnings has a mixed PPS/% label; leisure heading can be mistaken for a number of hours. The publication also alternates at least 8 and more than 8 hours.','Use annual PPS for median earnings and percentage meeting the weekly leisure threshold. Do not relabel leisure values as hours or silently choose between the inconsistent threshold phrasings.','EIGE 2025 report Annex 1, indicators 6 and 17; preserve all supplied numeric values.',status='partly fixed; threshold wording unresolved',category='source limitation')
issue('GEI-013','informational',{'release':2025,'countries':27,'EU_aggregate':1,'raw_sex':'Women'},'The supplied sources provide one release only and female raw observations only.','Audit all supplied 2025 observations. Do not carry 2022 base observations into 2025 or import live 2026 data. Male/total observations are outside the supplied scope.','Both Data!B14=2025; raw Data!B15=Women.',status='documented',category='source coverage')
issue('GEI-014','error','indice!M2',28,27,'The base native comment on indice!M1 explicitly excludes the EU aggregate from the number of entities. There are 27 Member States plus EU27 in data.')
issue('GEI-015','error','framework!F2:F48','Global row numbers are used as component order.','Use distinct sequential sibling orders within each parent, retaining absent historical nodes after active siblings.','Base native framework!F1 comment explicitly requires within-parent order, not global order.')
issue('GEI-016','error','native template features','The producer removed 2 extended-validation containers, threaded comments/person metadata and printer settings.','Restore the base native package and apply reviewed data/metadata edits, preserving native parts, relationships and untouched sheet XML. Remove the stale calculation chain for rebuilding.','Independent ZIP/XML part comparison of base and original export. Base header comments contain rules absent from the export.')
issue('GEI-017','warning','countries!M2','The base lookup example caches #N/A when L2 is empty.','Guard the original lookup with IF(L2="","",...) while preserving nonblank lookup behaviour.','Base countries!M2 cached value and formula.',category='inherited base defect')
issue('GEI-018','error','framework raw direction metadata','All raw indicators have positive direction, including low pay, pension gap, in-work poverty and intensive unpaid care.','Use -1 for the six adverse raw measures, and 0 for the EHW gender-segregation share whose relation to parity is not monotonic. Preserve all raw values.','Source labels and EIGE 2025 indicator definitions; native framework!K1 defines +1/-1/0. Raw direction is distinct from positive-direction aggregate equality scores.')
# Audit native package/template losses independently, not only workbook values.
package={}
with zipfile.ZipFile(BASE) as bz,zipfile.ZipFile(EXPORT) as ez:
    for key in ['base','export']:
        z=bz if key=='base' else ez
        package[key]={'parts':len(z.namelist()),'validation_extensions':sum(b'extLst' in z.read(p) for p in z.namelist() if p.startswith('xl/worksheets/') and p.endswith('.xml')),'zip_error':z.testzip()}
    package['missing_base_parts']=sorted(set(bz.namelist())-set(ez.namelist()))
print('COUNTS',dict(counts),'types',dict(actual_types),'base',len(base_fw),'original framework',len(original_fw),'absent',len(absent),'new',len(new),'native',package)
# New framework follows the base's level ordering, keeps every old node, and adds truly new indicators.
aggregate_order=[c for c,row in base_fw.items() if row[3]!='Indicator']
framework=[]; colors={}
agg_descriptions={
 'GEI':'Composite measure of gender equality across work, money, knowledge, time, power and health. Violence and intersecting inequalities are analysed separately.',
 'GEI_WOR':'Gender equality in employment participation, occupational segregation and low-paid work.',
 'GEI_MON':'Gender equality in earnings, pensions, partners earnings and in-work poverty.',
 'GEI_KNO':'Gender equality in educational attainment, vocational qualifications and fields of tertiary graduation.',
 'GEI_TIM':'Gender equality in unpaid care, daily housework, leisure and participation in public life.',
 'GEI_POW':'Gender balance in political, corporate and sports decision-making.',
 'GEI_HEA':'Gender equality in perceived health, healthy remaining life at age 65 and health behaviour.',
 'GEI_WOR_PAR':'Employment participation measured through full-time-equivalent employment and expected working-life duration.',
 'GEI_WOR_SQW':'Occupational segregation among ICT specialists and managers, and inequalities in low-paid employment.',
 'GEI_MON_FIR':'Financial resources measured through median annual earnings and the gender pension gap.',
 'GEI_MON_ECS':'Economic situation measured through earnings ratios within couples and in-work poverty in single or single-parent households.',
 'GEI_KNO_AAP':'Attainment in tertiary education and initial vocational education and training.',
 'GEI_KNO_SEG':'Gender composition of graduates in EHW and STEM tertiary fields.',
 'GEI_TIM_CAT':'Intensive childcare, intensive long-term care and daily housework.',
 'GEI_TIM_SOA':'Weekly leisure and voluntary, charitable or political activities.',
 'GEI_POW_POL':'Gender composition of government ministers, parliaments and regional or local assemblies.',
 'GEI_POW_ECO':'Gender composition of boards of the largest quoted companies.',
 'GEI_POW_SOC':'Gender composition of top decision bodies in the ten most popular national Olympic sports organisations.',
 'GEI_HEA_STA':'Self-rated health and healthy remaining life as a proportion of life expectancy at age 65.',
 'GEI_HEA_BEH':'Non-smoking, avoidance of heavy episodic drinking, physical activity and fruit/vegetable consumption.',
}
for code in aggregate_order:
    row=list(base_fw[code])
    if code in active:
        row[2]=agg_descriptions[code]+' Published 2025 score scale: 0-100 (100 = full gender equality).'
        row[12]='score (0-100)'; row[13]='score'; row[15]=0; row[16]=100
        row[20]='2025 revised methodology. Source: EIGE index scores, Data row 16.'
        colors[code]='neutral'
    else: colors[code]='red'
    framework.append(row)
for i,code in enumerate(raw_codes,1):
    row=list(base_fw[code] if code in reuse.values() else original_fw[original_raw[i-1]])
    row[0]=code; row[4]=parents[i-1]
    row[1]=str(raw.cell(17,i+1).value).strip()+' - Women'
    if i==6: row[1]='Median annual earnings, employed women aged 18-64 (PPS)'
    if i==17: row[1]='Weekly leisure-activity participation, women aged 16-74 (%)'
    if i==7: row[1]='Gender pension gap, population aged 65+ (%)'
    row[2]=(str(base_fw[code][2]).strip()+' ' if code in reuse.values() and base_fw[code][2] else '')+'Published raw value. Unit: '+units[i-1]+'. Source sex filter: Women.'
    row[12]=units[i-1]; row[13]='indicator'; row[14]=None; row[15]=None; row[16]=None
    row[10]=-1 if i in [5,7,9,14,15,16] else 0 if i==12 else 1
    row[20]='2025 release. Raw values, not normalised scores. Source sex filter: Women. No male or total observations supplied.'
    if i==7: row[20]+=' Gender pension gap is a between-sex measure despite the source filter.'
    if i==17: row[20]+=' Publication threshold wording differs: at least 8 hours in the label; more than 8 hours in the definition. Values preserved.'
    framework.append(row); colors[code]='neutral' if code in base_fw else 'green'
for code,row in base_fw.items():
    if row[3]=='Indicator' and code not in active:
        framework.append(list(row)); colors[code]='red'
siblings=collections.Counter()
for row in framework:
    siblings[row[4]]+=1; row[5]=siblings[row[4]]
assert len(framework)==len(base_fw)+len(new) and len({r[0] for r in framework})==len(framework)
fw_codes={r[0] for r in framework}
assert all(r[4] in fw_codes or r[4] is None for r in framework)
active_order=[r[0] for r in framework if r[0] in active]
entity_order=[data.cell(r,1).value for r in range(3,data.max_row+1) if data.cell(r,1).value]
matrix=[['unit code','year']+active_order]+[[entity,year]+[expected[(entity,year,c)] for c in active_order] for entity in entity_order]
comments=[
 ['Review of the supplied 2025 export. The source Time filter is 2025; extraction in 2026 is not a new release.'],
 ['Composite index: overall, domain and subdomain scores are on the published 0-100 scale. Base-indicator values are raw, with individual units in framework. No normalised fallback was needed.'],
 ['Coverage: 27 EU Member States and the EU27 aggregate; 2025 only. All 27 raw series use the supplied Women filter. Male and total values were not supplied and were not invented.'],
 ['EU27 is the published European Union aggregate rather than an ISO3 country. Its data row is highlighted yellow as required by ReadMe.'],
 [f'{len(absent)} base framework nodes absent from the supplied 2025 sources are preserved in red. {len(new)} genuinely new definitions are green. Absence from the supplied source is not proof of methodological removal.'],
 ['Nine continuing female raw series retain supported base codes. Revised definitions keep distinct codes; source ordinal numbers alone do not identify a continuing indicator.'],
 ['Raw sports governance belongs to Social power. Leisure participation is a percentage, not a number of hours; the publication uses inconsistent at least/more than 8-hour wording.'],
 ['Source metadata conflict: Last updated 30.04.2021 versus Time 2025 and extraction 21.08.2026. Source inputs were preserved and Time was used.'],
 ['The two broken, obsolete data scaled example formulas were cleared. Published scores and raw values were not rescaled.'],
 ['Official methodology evidence: EIGE Gender Equality Index 2025 report, Annex 1 (indicator definitions and hierarchy), and EIGE 2025 release (0-100 scale).'],
]
plan={'export':str(EXPORT),'base':str(BASE),'candidate':str(RUN/'candidate.xlsx'),'output':str(EXPORT.with_stem(EXPORT.stem+'_newversion')),'framework':framework,'framework_colors':colors,'active_codes':active_order,'data':matrix,'comments':comments,'changed_sheets':['indice','levels','framework','data','breakdowns','Comments','countries','(list)','data scaled'],'raw_aliases':orig_to_final,'new_codes':new,'absent_codes':absent,'continued_codes':list(reuse.values()),'edits':{'indice':{'D2':2025,'M2':27,'R2':'Original scores/values'},'levels':{'C4':'x','C5':'x'},'data scaled':{'C3':None,'D3':None}},'indice_row': [c.value for c in wb['indice'][2]][:19], 'breakdowns':[]}
report={'original_verdict':'critical errors; corrected copy required','classification':'composite index','scope_override':'User-authorised root/base/source layout; root export audited in place, no output/vN fabricated.','inputs':{str(p):hashlib.sha256(p.read_bytes()).hexdigest() for p in [BASE,EXPORT,SCORES,RAW]},'counts':dict(counts),'source_series':47,'score_series':20,'raw_series':27,'observations':len(expected),'numeric_types':dict(actual_types),'countries':27,'aggregate_entities':['EU27'],'releases':[2025],'framework':{'base':len(base_fw),'original':len(original_fw),'corrected':len(framework),'new':len(new),'absent_preserved_red':len(absent),'continued_raw_identifiers':len(reuse)},'guides':[],'template_instructions_read':['ReadMe','levels','Help with data types','help with categories'],'package':package,'issues':issues,'uncompleted_checks':['Native Microsoft Excel recalculation/reopening is not yet verified.'],'external_evidence':[{'url':'https://eige.europa.eu/sites/default/files/documents/gender-equality-index-2025-sharper-data-for-a-changing-world.pdf','used_for':'Annex 1: current definitions, raw units, hierarchy, and definition continuity; no additional observations imported.'},{'url':'https://eige.europa.eu/newsroom/news/new-eu-data-shows-women-need-work-15-1-2-months-earn-what-men-make-year?language_content_entity=en','used_for':'Published 2025 score scale 0-100 and release year.'}]}
for name,obj in [('edit-plan.json',plan),('audit.json',report),('issues.json',issues),('mapping.json',mapping),('value-comparison.json',comparison)]:
    (RUN/name).write_text(json.dumps(obj,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
print('ISSUES',[(i['id'],i['severity'],i['status']) for i in issues])
