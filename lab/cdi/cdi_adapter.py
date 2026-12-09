"""Extract the reviewed CDI 2025 column-F score blocks without recalculating sources."""
import json
import hashlib
from pathlib import Path

ROOT = Path(__file__).parent
BASE = 'data-hub_Commitment to Development_index_2023.xlsx'
inspection = json.loads((ROOT/'inspection.json').read_text(encoding='utf-8'))
base = inspection[BASE]
overall = json.loads((ROOT/'overall-2025.json').read_text(encoding='utf-8'))
# Each ordered list maps the inspected ranking blocks, including the first overall component block.
plans = {
    'Development Finance': ['C1','I1','I2'],
    'Investment': ['C2','I6','I4','I5','I7','I3','I8'],
    'Migration': ['C3','I9','I10','I13','I11','I12'],
    'Trade': ['C4','I14','I15','I16','I17','I18'],
    'Environment': ['C5','I19','I20','I21','I22','I23','I24','I25'],
    'Health': ['C6','I26','I27','I28','I29','I30','I31'],
    'Security': ['C7','I32','I33','I34','I35','I36'],
    'Technology': ['C8','I37','I38','I39','I40','I41','I42'],
}
aliases = {'Czechia':'CZE','Slovak Republic':'SVK','UAE':'ARE','Türkiye':'TUR'}
countries = {r[6]:r[7] for r in base['countries'][1:] if len(r)>7 and r[6] and r[7]}
countries.update(aliases)
framework = [list(r)+[None]*(21-len(r)) for r in base['framework']]
fw = {r[0]:r for r in framework[1:]}
records = {countries[r[0]]:{'Country':countries[r[0]],'Year':2025,'Values':{'CDI':r[1]},'Evidence':{'CDI':overall['url']+' (2025, income adjustment OFF, published integer score)'}} for r in overall['rows']}
assert len(records)==38
mapping = []
rounded_checks = []
web = {countries[r[0]]:dict(zip(overall['columns'][1:],r[1:])) for r in overall['rows']}
for stem,codes in plans.items():
    filename = stem+' 2025.xlsm'
    blocks = inspection[filename]['blocks']
    assert len(blocks)==len(codes),(filename,len(blocks),len(codes))
    for code,block in zip(codes,blocks):
        assert len(block['scores'])==38,(filename,code)
        title = next((c['D'] for _,c in block['context'] if isinstance(c.get('D'),str) and c['D'] not in ['Rank','RANKING TABLE','2025']),stem)
        mapping.append({'file':filename,'sheet':block['sheet'],'header_row':block['header_row'],'source_title':title,'code':code,'base_name':fw[code][1],'score_column':'F','country_column':'E','transform':'value * 100 (percentage encoding only)','evidence':f"{filename} / {block['sheet']} / ranking table headed row {block['header_row']}; semantic match to base {code}"})
        seen = set()
        for score in block['scores']:
            iso = countries[score['country']]
            assert iso not in seen; seen.add(iso)
            value = score['value']*100
            assert -1e-10 <= value <= 100+1e-10
            assert code not in records[iso]['Values']
            records[iso]['Values'][code]=value
            records[iso]['Evidence'][code]=f"{filename} / '{block['sheet']}'!E{score['row']},F{score['row']}"
            if code.startswith('C'):
                delta=abs(value-web[iso][code])
                rounded_checks.append({'country':iso,'code':code,'source':value,'website':web[iso][code],'difference':delta})
                assert delta<=0.5000000001,(iso,code,value,web[iso][code])
        assert seen==set(records)
        # All imported F blocks are already normalized scores, including the indicator blocks.
        fw[code][10]=1
        fw[code][13]='score'
        fw[code][15]=0
        fw[code][16]=100
assert set(c for r in records.values() for c in r['Values'])=={'CDI'}|{f'C{i}' for i in range(1,9)}|{f'I{i}' for i in range(1,43)}
# Migration row 10 explicitly separates Migrants (M:N) and Refugees (O), replacing
# the base's combined SC7. Retain that old grouping in red and add the two real groups.
fw['SC7'][5]=4
fw['SC8'][5]=3
fw['I9'][4]='SC24'; fw['I10'][4]='SC24'
fw['I11'][4]='SC25'; fw['I11'][5]=1
for code,name,order,desc in [
    ('SC24','Migrants',1,'Migrant inflow and female immigrants, grouped under Migrants in the 2025 source.'),
    ('SC25','Refugees',2,'Refugee hosting, grouped separately under Refugees in the 2025 source.')]:
    row=[None]*21; row[:6]=[code,name,desc,'Sub-Component','C3',order];row[10]=1
    framework.append(row)
missing=['SC7']; new=['SC24','SC25']
codes=['CDI']+[f'C{i}' for i in range(1,9)]+[f'I{i}' for i in range(1,43)]
levels=[list(r) for r in base['levels']]
for row in levels[1:]: row[2]='x' if row[0] in ['Index','Component','Indicator'] else None
notes=[
    'No index-specific processing guide was present in lab/cdi. Applied AGENTS.md, REUSABLE_TASK.md and the base ReadMe.',
    'Only the explicitly requested 2025 ranking sheets were imported, including the leading space in Development Finance sheet name " 2025". Other sheets were inspected as underlying calculations, exports and supporting raw data.',
    'User confirmed inclusion of every column F score block. There are 8 component blocks and 42 normalized indicator blocks. The latter retain their Indicator classification and are selected in levels; no raw indicator values were imported.',
    'Source F values are stored as 0-1 percentage fractions. Multiply by 100 to preserve their published percentage meaning on the base 0-100 scale. Preserve full available precision; do not round workbook scores to website display precision.',
    'Overall CDI scores use the 38 published integer scores from the CGD 2025 website, with country group All and income adjustment OFF. Higher precision overall values are not exposed in the visible table and are not invented.',
    'All 304 component scores agree with the corresponding website percentages to their displayed whole-percent precision.',
    'All 42 existing indicator identities remain represented. Migration separates Migrants and Refugees in source row 10. Old combined SC7 is retained in red, two new groupings SC24 and SC25 are green, and I9/I10/I11 are reparented accordingly. Other broad groups have supported counterparts in the source top header rows and website.',
    'No synthetic scores are calculated for unscored thematic or subcomponent groupings. SC1 and SC2 are structural single-indicator groupings; their actual F blocks are exported once as I1 and I2.',
    'Only 2025 source scores replace the base data. The 2023 base values are a framework reference, not current-source observations. Russia and Israel are absent from this release and are not carried forward.',
    'Ranks (column D), raw metrics, standardised z-scores, income-adjusted scores, right-hand calculation and comparison tables, and raw historical input years are excluded.',
    'Country aliases: Czechia=CZE, Slovak Republic=SVK, UAE=ARE, Türkiye/Turkey=TUR, verified against the base countries lookup.',
    'The original auxiliary data scaled sheet contains two #REF! cells. It is unrelated to imported scores and is preserved unchanged.',
]
payload={'base':BASE,'release':2025,'framework':framework,'new':new,'missing':missing,'levels':levels,'data_codes':codes,'records':sorted(records.values(),key=lambda r:r['Country']),'mapping':mapping,'notes':notes,'source_hashes':{f:hashlib.sha256((ROOT/f).read_bytes()).hexdigest() for f in [BASE]+[x+' 2025.xlsm' for x in plans]},'website_component_checks':rounded_checks}
(ROOT/'mapping.json').write_text(json.dumps({'BaseFile':BASE,'NormalizedFile':'normalized.json','Components':mapping,'CountryAliases':aliases,'Notes':notes},ensure_ascii=False,indent=2),encoding='utf-8')
(ROOT/'normalized.json').write_text(json.dumps(payload['records'],ensure_ascii=False,indent=2),encoding='utf-8')
(ROOT/'build-input.json').write_text(json.dumps(payload,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps({'countries':38,'release':2025,'scored_series':len(codes),'source_blocks':len(mapping),'scores':38*len(codes),'website_component_checks':len(rounded_checks),'new':new,'missing':missing}))
