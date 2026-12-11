import json,sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')
RUN=Path(__file__).resolve().parent
a=json.loads((RUN/'audit.json').read_text(encoding='utf-8'))
lines=['# GEI independent audit','',
 '**Original export: critical mapping errors. Reviewed copy: corrected, with all 1,316 supplied observations verified.**','',
 'The user explicitly selected the root export, the old workbook in `base/`, and both workbooks in `source/`. This overrides the normal numbered-output layout. No version number was invented. No local processing guides were present. The complete base ReadMe and native header comments were reviewed.','',
 '## Coverage and result','',
 '| Measure | Original export | Reviewed copy |','| --- | ---: | ---: |',
 '| Required observations | 1,316 | 1,316 |',
 '| Source-matched numeric values | 868 | 1,316 |',
 '| Incorrectly assigned values | 448 | 0 |',
 '| Missing / extra observations | 0 / 0 | 0 / 0 |',
 '| Duplicate observation keys | 0 | 0 |',
 '| Aggregate score series | 20 | 20 |',
 '| Raw indicator series | 27 | 27 |',
 '| Framework nodes | 47 | 132 |','',
 'Coverage is 2025 only, with 27 EU Member States and the EU27 aggregate. All raw observations use the source filter Women. The number-of-entities field is 27 because the template explicitly excludes the EU aggregate. Values were checked exactly at supplied precision, with zero numeric tolerance. All 1,316 observations are native numbers.','',
 'This is a composite index. The overall index, six domains and 13 supplied subdomains use published scores on the 0–100 scale. The 27 base indicators use raw values with individual units. No normalised-value fallback was required. The supplied files contain no additional releases or male/total raw observations; none were invented or copied from the old base.','',
 '## Findings','']
for issue in a['issues']:
    scope=issue['scope']
    if isinstance(scope,dict):scope=json.dumps(scope,ensure_ascii=False)
    actual=issue['actual'];expected=issue['expected'];evidence=issue['evidence']
    if isinstance(actual,(dict,list)):actual=json.dumps(actual,ensure_ascii=False)
    if isinstance(expected,(dict,list)):expected=json.dumps(expected,ensure_ascii=False)
    if isinstance(evidence,dict):
        if issue['id']=='GEI-001': evidence='All 448 affected cells, source references, actual values and expected values are listed in value-comparison.json.'
        elif issue['id']=='GEI-003': evidence='Complete absent/new/continued code lists and identity mapping are in edit-plan.json and mapping.json.'
        else:evidence=json.dumps(evidence,ensure_ascii=False)
    lines += [f"### {issue['id']} — {issue['severity']} — {issue['status']}",'',f"Scope: {scope}. Classification: {issue['category']}.",'',f'Original: {actual}','',f'Correction / expected result: {expected}','',f'Evidence: {evidence}','']
lines += ['## Mapping example','',
 '| Original export cell | Component | Original | Correct | Independent source |','| --- | --- | ---: | ---: | --- |',
 '| data!E3 | Money, EU27 | 82.1 | 73.9 | Scores Data!F27 |',
 '| data!H3 | Power, EU27 | 76.1 | 40.5 | Scores Data!O27 |',
 '| data!I3 | Health, EU27 | 71.7 | 86.2 | Scores Data!S27 |','',
 '## Framework handling','',
 'All 114 old framework identifiers remain. Nine supported continuing female series retain their old W identifiers. There are 18 genuinely new definitions, shown in green. The 85 base nodes absent from the supplied source are retained in red. Red denotes absence from these files and does not by itself establish methodological removal. Revised or insufficiently evidenced definitions were kept distinct rather than equated by their numeric suffixes.','',
 'The nine continued identifiers are duration of working life, ministers, parliament, regional/local assemblies, quoted-company boards, Olympic sports governance, perceived health, non-smoking/non-harmful-drinking, and physical activity/fruit/vegetable consumption. Mapping evidence includes base definitions and the 2025 publication.','',
 'Raw indicator directions were corrected as metadata only; no raw values were inverted. Six adverse measures use negative direction: low pay, pension gap, in-work poverty, intensive childcare, intensive long-term care and daily housework. The EHW segregation share is contextual (direction 0), since a larger female share alone is not a monotonic measure of equality. Aggregate equality scores retain positive direction.','',
 '## Preservation and validation','',
 '- Source, base and original-export SHA-256 hashes were unchanged. Hashes are recorded in audit.json.',
 '- The reviewed file was reconstructed around the native base package to recover lost validations, threaded comments and print settings. It contains Artifact Tool-authored, source-checked edits. Untouched ReadMe, developer, category and help-sheet XML remains byte-for-byte identical to the base.',
 '- Extended validation containers, header comments, native relationships, named ranges, styles, sheet order and template features were preserved or restored. Parent validation and framework references were extended to the complete framework.',
 '- XLSX ZIP integrity, every XML part and every internal relationship target were checked. The stale calculation chain was removed for rebuilding. Calculation is Automatic except data tables, with iteration enabled (100 iterations, 0.001 change).',
 '- All observation keys, coverage, values, missing markers, numeric types, node codes, parents, absence of hierarchy cycles, units/scales and full-row highlights were checked against fresh reads of the source and saved output.',
 '- Worksheet element-order and formula checks passed. The two broken obsolete scaling formulas were cleared; four remaining simple direct-link caches were refreshed. The empty country-lookup helper was guarded.',
 '- Changed import data, framework definitions/units, level selection, release metadata and Comments were rendered for visual inspection. Long import headers and parent codes were given sufficient width.',
 '- An in-memory calculation check verified that the guarded country lookup returns AUT for Austria and an empty result for a blank input. This did not alter the delivered workbook.',
 '- Native Microsoft Excel reopening/recalculation was not performed. Artifact rendering, typed-reader reopening and package/formula checks do not prove native Excel behaviour.',
 '', '## Remaining limitations','',
 'The sources retain contradictory update/extraction dates, and the publication uses inconsistent leisure-threshold wording (at least eight versus more than eight hours). The reviewed workbook preserves all supplied values and describes leisure as a percentage meeting the published weekly threshold. It does not claim to resolve that publication ambiguity. No other supplied observations remain mismatched.','',
 '## Official methodology references','']
for source in a['external_evidence']:lines += [f"- {source['url']} — {source['used_for']}"]
lines += ['', '## Audit evidence','',
 '- `issues.json`: complete issue list, classifications, scopes and fixed/unresolved status.',
 '- `value-comparison.json`: all 1,316 original-export comparisons and source-cell references, including the 448 mismatches.',
 '- `mapping.json`: series identities, source header cells, roles, units/scales, sex scope and fallback status.',
 '- `verification.json`: saved-copy results, original hashes, native-feature preservation and calculation settings.',
 '- `inspection.json`, `details.txt` and the run scripts: full inspection and reproducible audit/correction evidence.','']
(RUN/'audit-report.md').write_text('\n'.join(lines),encoding='utf-8')
print(RUN/'audit-report.md')
