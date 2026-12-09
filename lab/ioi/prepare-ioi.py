"""Inspect and normalize this IOI pair, retaining source-cell evidence."""
import argparse
import hashlib
import json
import math
from collections import Counter
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent
parser = argparse.ArgumentParser()
parser.add_argument('--series', required=True, choices=['ioi_eur', 'ioi_int', 'both'])
args = parser.parse_args()
source = next(p for p in ROOT.glob('*.xlsx') if 'source' in p.name.lower() and '_newversion' not in p.name)
base = next(p for p in ROOT.glob('*.xlsx') if 'source' not in p.name.lower() and '_newversion' not in p.name and not p.name.startswith('~$'))
source_wb = openpyxl.load_workbook(source, data_only=True)
base_wb = openpyxl.load_workbook(base, data_only=True)
formula_wb = openpyxl.load_workbook(base, data_only=False)
assert (ROOT / 'guide.txt').read_text(encoding='utf-8-sig').strip() == '', 'Read the changed guide before proceeding.'

def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

def matrix(sheet, rows, columns):
    return [[sheet.cell(r,c).value for c in range(1,columns+1)] for r in range(1,rows+1)]

aliases = {}
for row in base_wb['countries'].iter_rows(min_row=2, values_only=True):
    if row[3]:
        for value in (row[2], row[3], row[4], row[6]):
            if value:
                assert str(value) not in aliases or aliases[str(value)] == row[3]
                aliases[str(value)] = row[3]
aliases['EU27_2020'] = 'EU27'  # Existing base aggregate code, distinct from the arithmetic average.
aliases['EU27 average'] = 'EU27 average'
iso3 = {str(r[3]) for r in base_wb['countries'].iter_rows(min_row=2,values_only=True) if r[3]}

plans = [
    {'sheet':'tra_pop','code':'TRA_POP','first':4,'last':49},
    {'sheet':'p_pct_pop','code':'PCT_POP','first':4,'last':50},
    {'sheet':'kiabi','code':'iKIABI','first':4,'last':49},
    {'sheet':'good_va','code':'GOOD_VA','first':4,'last':49},
    {'sheet':'serv_va','code':'SERV_VA','first':4,'last':49},
    {'sheet':'ent','code':'iENT','first':4,'last':49},
]
if args.series == 'both':
    plans = [{'sheet':'ioi_eur','code':'IOI','first':4,'last':49}, {'sheet':'ioi_int','code':'IOI_INT','first':4,'last':50}] + plans
else:
    plans = [{'sheet':args.series,'code':'IOI','first':4,'last':49 if args.series=='ioi_eur' else 50}] + plans
observations = []
records = {}
periods = {}
for plan in plans:
    sheet = source_wb[plan['sheet']]
    headers = []
    for column in range(2,13):
        label = str(sheet.cell(3,column).value)
        timepoint = int(label[:4])
        assert timepoint == 2012 + column
        actual_year = int(label.split('(')[1].split(')')[0]) if '(' in label else None
        headers.append({'column':openpyxl.utils.get_column_letter(column),'label':label,'timepoint':timepoint,'actual_year':actual_year})
    periods[plan['sheet']] = headers
    for row in range(plan['first'],plan['last']+1):
        country_label = sheet.cell(row,1).value
        assert country_label in aliases, (plan['sheet'], row, country_label)
        country = aliases[country_label]
        for column, period in zip(range(2,13),headers):
            cell = sheet.cell(row,column)
            value = cell.value
            if value is None or str(value).strip().lower() in {'na','n/a','nan',':','..','-'}:
                value = 'n/a'
            else:
                assert isinstance(value,(int,float)) and not isinstance(value,bool) and math.isfinite(value), (cell.coordinate,value)
            key = (country,period['timepoint'])
            record = records.setdefault(key,{'Country':country,'Year':str(period['timepoint']),'Values':{},'Evidence':[]})
            assert plan['code'] not in record['Values'], (key,plan['code'])
            record['Values'][plan['code']] = value
            record['Evidence'].append(f"{plan['code']}: {sheet.title}!{cell.coordinate}, timepoint {sheet.title}!{period['column']}3, country {sheet.title}!A{row}")
            observations.append({'sheet':sheet.title,'cell':cell.coordinate,'country_cell':f'A{row}','country_label':country_label,'country':country,'timepoint':period['timepoint'],'actual_year':period['actual_year'],'code':plan['code'],'value':value})

# Diagnose every duplicate/presentation block against each sheet's first table.
duplicate_checks = []
for name, header_row, end_row in [('ioi_eur',54,82),('ioi_int',52,71)]:
    sheet = source_wb[name]
    primary = {sheet.cell(r,1).value:r for r in range(4,50 if name=='ioi_eur' else 51)}
    eur = source_wb['ioi_eur']
    eur_rows = {eur.cell(r,1).value:r for r in range(4,50)}
    compared = conflicts = eur_matches = 0
    samples = []
    for r in range(header_row+1,end_row+1):
        label = sheet.cell(r,1).value
        for c in range(2,13):
            compared += 1
            value = sheet.cell(r,c).value
            same = value == sheet.cell(primary[label],c).value
            conflicts += not same
            eur_matches += value == eur.cell(eur_rows[label],c).value
            if not same and len(samples)<3:
                samples.append({'country':label,'timepoint':2012+c,'primary_cell':f'{name}!{sheet.cell(primary[label],c).coordinate}','primary_value':sheet.cell(primary[label],c).value,'later_cell':f'{name}!{sheet.cell(r,c).coordinate}','later_value':value})
    duplicate_checks.append({'sheet':name,'later_header_row':header_row,'cells':compared,'conflicts_with_own_primary':conflicts,'matches_with_eur_primary':eur_matches,'samples':samples})

framework = matrix(base_wb['framework'],12,24)
present = {p['code'] for p in plans}
missing = [r[0] for r in framework[1:] if r[0] not in present]
for row in framework[1:]:
    if row[0] in present:
        row[15] = 2024
if args.series=='both':
    newrow = list(framework[1])
    newrow[0:3] = ['IOI_INT','Innovation Output Indicator (international comparison)', 'Overall IOI scores from the primary ioi_int table. Distinct from the ioi_eur comparison series.']
    newrow[5] = 2
    newrow[15] = 2024
    framework.append(newrow)
selected = {str(r[0]):int(r[1]) for r in base_wb['levels'].iter_rows(min_row=2,values_only=True) if str(r[2]).lower()=='x'}
codes = [r[0] for _,r in sorted(enumerate(framework[1:]),key=lambda item:(selected.get(item[1][3],999),item[0])) if r[3] in selected]
data = [[base_wb['data']['A1'].value]+[None]*(len(codes)+1),['unit code','year']+codes]
ordered_records = [records[k] for k in sorted(records,key=lambda k:(-k[1],k[0]))]
for record in ordered_records: record['Evidence']='; '.join(record['Evidence'])
for record in ordered_records:
    data.append([record['Country'],int(record['Year'])]+[record['Values'].get(code,'n/a') for code in codes])
countries = sorted({r['Country'] for r in ordered_records if r['Country'] in iso3})
aggregates = sorted({r['Country'] for r in ordered_records if r['Country'] not in iso3})
indice = matrix(base_wb['indice'],2,19)
indice[1][3] = 2025
indice[1][12] = len(countries)

notes = [
    'guide.txt was present but empty; no index-specific processing rules were supplied.',
    f'Overall IOI series selection: {args.series}. Use only the first full table of each selected sheet. Later blocks are diagnosed separately and excluded to prevent duplicate country/year/component keys.',
    'Use the leading timepoint year in row 3, not the actual year in parentheses. All supplied series cover timepoints 2014-2024. The release edition is 2025.',
    'The explicitly selected Index, Topic and Indicator levels in the base and its populated raw-indicator columns take precedence over generic index-only guidance in ReadMe. Import all six raw indicator series.',
    'Map raw kiabi to iKIABI and raw ent to iENT; do not substitute these raw percentages for the absent normalized Topic scores KIABI or ENT.',
    'Retain IP, KIABI, ENT and TECH_CAP as red structural Topic rows. Their scores are not in the source; write n/a for all years instead of reusing stale base scores or computing unrequested aggregates.',
    'Preserve the EU27_2020 aggregate under existing base code EU27. Keep EU27 average separately as its source label. Highlight non-ISO aggregate data rows yellow and explain them on Comments.',
    'Map countries using the base countries sheet iso2/eurostat columns to iso3, including EL to GRC and UK to GBR. Do not retain countries with no observations in the selected source tables.',
    'No ranks, derived scores, renormalization, extrapolation or new topic calculations are imported. Normalize NA to n/a and preserve numeric precision.',
    'Update indice latest release to edition 2025 and number entities to the exported country count, excluding aggregate rows. Update framework year_reference to latest timepoint 2024 for supplied components; retain other supported metadata.',
    'Preserve unrelated sheets and workbook parts, including template example breakdowns, hidden data scaled errors, country helper errors and external links. The source supplies no breakdown dimensions.',
    'Retain existing report/data URLs because no replacement URL or final DOI is supplied; these links refer to earlier publications and need editorial review.',
]
comments = matrix(base_wb['Comments'],2,19)
for text in [
    f'Conversion: Innovation Output Indicator 2025 edition. Overall scores use {args.series}. Observation years use timepoint 2014-2024, not the parenthesized actual years.',
    'IP, KIABI, ENT and TECH_CAP are retained in the framework but their topic scores are absent from this source. Their data values are n/a.',
    'EU27 is the source EU27_2020 aggregate using the existing base code. EU27 average is a separate arithmetic average supplied only on p_pct_pop. These aggregate rows have no ISO3 country code and are highlighted yellow.',
    'The source contains later presentation tables with repeated country/year keys. These were excluded. The main and later ioi_int tables have conflicting values; consult the conversion report for the approved selection.',
    'The supplied source identifies the 2025 edition but has no replacement publication/data URL or final DOI. Existing URLs were retained and require editorial review.',
]:
    comments.append([text]+[None]*18)

mapping = {'SourceFile':source.name,'BaseFile':base.name,'Guide':{'File':'guide.txt','Rules':[],'Status':'empty'},'Series':args.series,'YearRule':'timepoint','Sheets':[],'SourceTables':plans,'NormalizedFile':'normalized.json','Components':[{'Source':p['sheet'],'Code':p['code'],'Evidence':f"Source {p['sheet']}!A2 (or IOI table title), base framework name/description and hierarchy."} for p in plans],'CountrySheet':'countries','CountryNameColumn':'C','CountryCodeColumn':'D','CountryAliases':{k:v for k,v in aliases.items() if k in {o['country_label'] for o in observations}},'MissingComponents':missing,'Notes':notes}
prepared = {'base':str(base),'source':str(source),'output':str(ROOT/(base.stem+'_newversion.xlsx')),'hashes':{source.name:sha(source),base.name:sha(base)},'mapping':mapping,'framework':framework,'data':data,'indice':indice,'comments':comments,'codes':codes,'records':ordered_records,'periods':periods,'countries':countries,'aggregates':aggregates,'observations':observations,'duplicates':duplicate_checks,'numeric_sums':dict((p['code'],math.fsum(o['value'] for o in observations if o['code']==p['code'] and isinstance(o['value'],(int,float)))) for p in plans)}
for filename,obj in [('mapping.json',mapping),('normalized.json',ordered_records),('prepared.json',prepared)]:
    (ROOT/filename).write_text(json.dumps(obj,ensure_ascii=False,indent=2,default=str),encoding='utf-8')
print(json.dumps({'series':args.series,'rows':len(data)-2,'countries':len(countries),'aggregates':aggregates,'codes':codes,'source_cells':len(observations),'missing':missing,'duplicates':duplicate_checks},ensure_ascii=False,indent=2))
