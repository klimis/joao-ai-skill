# GEI independent audit

**Original export: critical mapping errors. Reviewed copy: corrected, with all 1,316 supplied observations verified.**

The user explicitly selected the root export, the old workbook in `base/`, and both workbooks in `source/`. This overrides the normal numbered-output layout. No version number was invented. No local processing guides were present. The complete base ReadMe and native header comments were reviewed.

## Coverage and result

| Measure | Original export | Reviewed copy |
| --- | ---: | ---: |
| Required observations | 1,316 | 1,316 |
| Source-matched numeric values | 868 | 1,316 |
| Incorrectly assigned values | 448 | 0 |
| Missing / extra observations | 0 / 0 | 0 / 0 |
| Duplicate observation keys | 0 | 0 |
| Aggregate score series | 20 | 20 |
| Raw indicator series | 27 | 27 |
| Framework nodes | 47 | 132 |

Coverage is 2025 only, with 27 EU Member States and the EU27 aggregate. All raw observations use the source filter Women. The number-of-entities field is 27 because the template explicitly excludes the EU aggregate. Values were checked exactly at supplied precision, with zero numeric tolerance. All 1,316 observations are native numbers.

This is a composite index. The overall index, six domains and 13 supplied subdomains use published scores on the 0–100 scale. The 27 base indicators use raw values with individual units. No normalised-value fallback was required. The supplied files contain no additional releases or male/total raw observations; none were invented or copied from the old base.

## Findings

### GEI-001 — critical — fixed

Scope: {"sheet": "data", "range": "E3:T30", "affected_values": 448, "affected_series": 16}. Classification: converter error.

Original: Score values were copied in source order below headers reordered by framework level.

Correction / expected result: Match each score column to its source header and code.

Evidence: All 448 affected cells, source references, actual values and expected values are listed in value-comparison.json.

### GEI-002 — error — fixed

Scope: indice!D2. Classification: converter error.

Original: 2026

Correction / expected result: 2025

Evidence: Both source Data!B14 cells specify 2025; extraction date 2026 is not a release year.

### GEI-003 — error — fixed

Scope: {"sheet": "framework", "missing_base_codes": 94, "continued_raw_codes_restored": 9, "absent_base_nodes_restored_red": 85}. Classification: converter error.

Original: 94 base framework identifiers disappeared rather than preserving continued identities or absent components.

Correction / expected result: Retain the 9 supported continuing raw identifiers and preserve 85 absent base nodes in red. New definitions remain separate and green.

Evidence: Complete absent/new/continued code lists and identity mapping are in edit-plan.json and mapping.json.

### GEI-004 — error — fixed

Scope: {"sheet": "framework/data", "raw_indicators": 27, "observations": 756}. Classification: converter error.

Original: Source sex filter Women is absent from raw series identity and descriptions.

Correction / expected result: Make female scope explicit in raw indicator names and footnotes. Do not invent male or total values.

Evidence: Gender Equality  Indicators.xlsx:Data!A15:B15. Retain supported W codes and explicitly label the other raw series.

### GEI-005 — error — fixed

Scope: levels!C4:C5. Classification: converter error.

Original: [null, null]

Correction / expected result: ["x", "x"]

Evidence: Both source titles and headings establish 13 subdomains and 27 raw indicators, all already present in data.

### GEI-006 — error — fixed

Scope: {"sheet": "framework", "raw_unit_cells": 27}. Classification: converter error.

Original: All 27 raw explorer_unit metadata fields are empty.

Correction / expected result: Populate each indicator-specific raw unit and population/sex scope; preserve raw values and clear score-scale fields for raw series.

Evidence: Raw source Data!B17:AB17; EIGE 2025 report Annex 1 pp.129-134. Median earnings is annual PPS, not a percent or a monthly amount.

### GEI-007 — error — fixed

Scope: framework!E44 (original). Classification: converter error.

Original: GEI_POW_ECO

Correction / expected result: GEI_POW_SOC

Evidence: EIGE 2025 report Annex 1: indicator 23 (sports organisations) belongs to social power, not economic power. Restore GEI_POW_SOC_24W.

### GEI-008 — error — fixed

Scope: {"sheet": "framework", "aggregate_descriptions": 20}. Classification: converter error.

Original: Descriptions retain the old 1-100 scale and obsolete concepts, despite numeric bounds 0-100.

Correction / expected result: Use current 2025 definitions and state the 0-100 score scale in each active aggregate description and unit.

Evidence: EIGE 2025 official release confirms the revised 0-100 scale; Annex 1 confirms revised component definitions.

### GEI-009 — warning — fixed

Scope: data!A3:AW3 (EU27). Classification: converter error.

Original: EU27 is retained without the template-required non-ISO highlighting/comment.

Correction / expected result: Retain EU27 as the published aggregate, mark its data row yellow and explain it in Comments.

Evidence: Source region is European Union - 27 countries (from 2020); base ReadMe!D17 permits non-ISO entities with yellow row highlighting and Comments.

### GEI-010 — warning — fixed

Scope: {"sheet": "data scaled", "cells": ["C3", "D3"]}. Classification: inherited base defect.

Original: Two obsolete scaling example formulas contain #REF! and are inherited from the base.

Correction / expected result: Clear only the two broken formulas; keep the unused legacy scaling sheet and its instructions. No scaling is performed.

Evidence: Base and original export data scaled!C3:D3.

### GEI-011 — warning — unresolved

Scope: {"source": "both Data!B3 and B4"}. Classification: source limitation.

Original: Last updated is 30.04.2021, while Time is 2025 and extraction is 21.08.2026.

Correction / expected result: Use the explicit Time=2025 filter; preserve the contradictory source metadata and disclose it.

Evidence: Both supplied sources have the same timestamp inconsistency.

### GEI-012 — warning — partly fixed; threshold wording unresolved

Scope: source raw Data!G17 and R17. Classification: source limitation.

Original: Median earnings has a mixed PPS/% label; leisure heading can be mistaken for a number of hours. The publication also alternates at least 8 and more than 8 hours.

Correction / expected result: Use annual PPS for median earnings and percentage meeting the weekly leisure threshold. Do not relabel leisure values as hours or silently choose between the inconsistent threshold phrasings.

Evidence: EIGE 2025 report Annex 1, indicators 6 and 17; preserve all supplied numeric values.

### GEI-013 — informational — documented

Scope: {"release": 2025, "countries": 27, "EU_aggregate": 1, "raw_sex": "Women"}. Classification: source coverage.

Original: The supplied sources provide one release only and female raw observations only.

Correction / expected result: Audit all supplied 2025 observations. Do not carry 2022 base observations into 2025 or import live 2026 data. Male/total observations are outside the supplied scope.

Evidence: Both Data!B14=2025; raw Data!B15=Women.

### GEI-014 — error — fixed

Scope: indice!M2. Classification: converter error.

Original: 28

Correction / expected result: 27

Evidence: The base native comment on indice!M1 explicitly excludes the EU aggregate from the number of entities. There are 27 Member States plus EU27 in data.

### GEI-015 — error — fixed

Scope: framework!F2:F48. Classification: converter error.

Original: Global row numbers are used as component order.

Correction / expected result: Use distinct sequential sibling orders within each parent, retaining absent historical nodes after active siblings.

Evidence: Base native framework!F1 comment explicitly requires within-parent order, not global order.

### GEI-016 — error — fixed

Scope: native template features. Classification: converter error.

Original: The producer removed 2 extended-validation containers, threaded comments/person metadata and printer settings.

Correction / expected result: Restore the base native package and apply reviewed data/metadata edits, preserving native parts, relationships and untouched sheet XML. Remove the stale calculation chain for rebuilding.

Evidence: Independent ZIP/XML part comparison of base and original export. Base header comments contain rules absent from the export.

### GEI-017 — warning — fixed

Scope: countries!M2. Classification: inherited base defect.

Original: The base lookup example caches #N/A when L2 is empty.

Correction / expected result: Guard the original lookup with IF(L2="","",...) while preserving nonblank lookup behaviour.

Evidence: Base countries!M2 cached value and formula.

### GEI-018 — error — fixed

Scope: framework raw direction metadata. Classification: converter error.

Original: All raw indicators have positive direction, including low pay, pension gap, in-work poverty and intensive unpaid care.

Correction / expected result: Use -1 for the six adverse raw measures, and 0 for the EHW gender-segregation share whose relation to parity is not monotonic. Preserve all raw values.

Evidence: Source labels and EIGE 2025 indicator definitions; native framework!K1 defines +1/-1/0. Raw direction is distinct from positive-direction aggregate equality scores.

## Mapping example

| Original export cell | Component | Original | Correct | Independent source |
| --- | --- | ---: | ---: | --- |
| data!E3 | Money, EU27 | 82.1 | 73.9 | Scores Data!F27 |
| data!H3 | Power, EU27 | 76.1 | 40.5 | Scores Data!O27 |
| data!I3 | Health, EU27 | 71.7 | 86.2 | Scores Data!S27 |

## Framework handling

All 114 old framework identifiers remain. Nine supported continuing female series retain their old W identifiers. There are 18 genuinely new definitions, shown in green. The 85 base nodes absent from the supplied source are retained in red. Red denotes absence from these files and does not by itself establish methodological removal. Revised or insufficiently evidenced definitions were kept distinct rather than equated by their numeric suffixes.

The nine continued identifiers are duration of working life, ministers, parliament, regional/local assemblies, quoted-company boards, Olympic sports governance, perceived health, non-smoking/non-harmful-drinking, and physical activity/fruit/vegetable consumption. Mapping evidence includes base definitions and the 2025 publication.

Raw indicator directions were corrected as metadata only; no raw values were inverted. Six adverse measures use negative direction: low pay, pension gap, in-work poverty, intensive childcare, intensive long-term care and daily housework. The EHW segregation share is contextual (direction 0), since a larger female share alone is not a monotonic measure of equality. Aggregate equality scores retain positive direction.

## Preservation and validation

- Source, base and original-export SHA-256 hashes were unchanged. Hashes are recorded in audit.json.
- The reviewed file was reconstructed around the native base package to recover lost validations, threaded comments and print settings. It contains Artifact Tool-authored, source-checked edits. Untouched ReadMe, developer, category and help-sheet XML remains byte-for-byte identical to the base.
- Extended validation containers, header comments, native relationships, named ranges, styles, sheet order and template features were preserved or restored. Parent validation and framework references were extended to the complete framework.
- XLSX ZIP integrity, every XML part and every internal relationship target were checked. The stale calculation chain was removed for rebuilding. Calculation is Automatic except data tables, with iteration enabled (100 iterations, 0.001 change).
- All observation keys, coverage, values, missing markers, numeric types, node codes, parents, absence of hierarchy cycles, units/scales and full-row highlights were checked against fresh reads of the source and saved output.
- Worksheet element-order and formula checks passed. The two broken obsolete scaling formulas were cleared; four remaining simple direct-link caches were refreshed. The empty country-lookup helper was guarded.
- Changed import data, framework definitions/units, level selection, release metadata and Comments were rendered for visual inspection. Long import headers and parent codes were given sufficient width.
- An in-memory calculation check verified that the guarded country lookup returns AUT for Austria and an empty result for a blank input. This did not alter the delivered workbook.
- Native Microsoft Excel reopening/recalculation was not performed. Artifact rendering, typed-reader reopening and package/formula checks do not prove native Excel behaviour.

## Remaining limitations

The sources retain contradictory update/extraction dates, and the publication uses inconsistent leisure-threshold wording (at least eight versus more than eight hours). The reviewed workbook preserves all supplied values and describes leisure as a percentage meeting the published weekly threshold. It does not claim to resolve that publication ambiguity. No other supplied observations remain mismatched.

## Official methodology references

- https://eige.europa.eu/sites/default/files/documents/gender-equality-index-2025-sharper-data-for-a-changing-world.pdf — Annex 1: current definitions, raw units, hierarchy, and definition continuity; no additional observations imported.
- https://eige.europa.eu/newsroom/news/new-eu-data-shows-women-need-work-15-1-2-months-earn-what-men-make-year?language_content_entity=en — Published 2025 score scale 0-100 and release year.

## Audit evidence

- `issues.json`: complete issue list, classifications, scopes and fixed/unresolved status.
- `value-comparison.json`: all 1,316 original-export comparisons and source-cell references, including the 448 mismatches.
- `mapping.json`: series identities, source header cells, roles, units/scales, sex scope and fallback status.
- `verification.json`: saved-copy results, original hashes, native-feature preservation and calculation settings.
- `inspection.json`, `details.txt` and the run scripts: full inspection and reproducible audit/correction evidence.
