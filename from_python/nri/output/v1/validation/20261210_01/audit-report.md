# NRI independent audit — output/v1

**Original verdict: incomplete country/indicator coverage and outdated framework. Reviewed copy: fully reconciled to supplied 2025 scores, with an explicit user exception permitting normalised base-indicator scores.**

## Scope, guides and classification

The highest numeric output version is v1. The original export.xlsx was assessed independently against nri-2025-dataset.xlsx and data-hub_NetworkReadiness_index_2023.xlsx. All source sheets and native template instructions were inspected. The local input/user/guide.txt requires using only the NRI 2025 sheet and states component codes are on row 2. That statement is true for locating codes, but numeric publication codes have changed meaning for some leaves and cannot replace semantic identity checks. No other export workbook is present. Inputs, original export and producer logs are unchanged.

NRI is a composite index: one overall index, four pillars, twelve sub-pillars and 53 base indicators in 2025. The supplied primary sheet has overall score C, pillar scores E:H, sub-pillar scores M:X, base-indicator scores AK:CK, and duplicate rank blocks I:L, Y:AJ, CL:EL. Administrative ISO2 column D and blank EM:ER are excluded. All 11 other source tabs are summaries, rankings, country-code support or a profile index; none supplies eligible additional raw observations or releases under the guide. Source support tables have stale 2024 headings and 508 broken-reference formulas, which are excluded and preserved unchanged. The primary sheet has no formulas or error cells.

The edition remains 2025 even though the report was released in 2026: source B3:B129 and the publisher edition title consistently say NRI 2025. No calendar-year relabelling was applied.

## Full comparison

| Measure | Original v1 | Reviewed copy |
| --- | ---: | ---: |
| Economies | 126 | 127 |
| Aggregate series | 17 | 17 |
| Indicator series in data | 0 | 53 |
| Numeric scores | 2,142 | 8,184 |
| Numeric scores matching source | 2,142 | 8,184 |
| Missing supplied numeric scores | 6,042 | 0 |
| Source n/a cells represented | 0 | 706 |
| Mismatched / extra numeric values | 0 / 0 | 0 / 0 |
| Duplicates | 0 | 0 |
| Framework nodes | 75 | 70 |

The reviewed dataset has 8,890 observation slots (127 × 70): 8,184 numeric values and 706 intentional n/a cells. The original lacks 6,748 slots, comprising 17 TTO aggregate scores and all 6,731 indicator slots. Indicator slots comprise 6,025 numeric scores and 706 n/a cells. No rounding, rescaling, rank substitution or aggregate recomputation was applied. Numbers display to two decimals for legibility while their full source precision remains stored. Comparisons use exact typed equality.

## Base-indicator value choice

All 53 source indicator columns are published normalised scores. No raw indicator measurement columns or individual raw units are supplied. Public raw-value availability was not established and this review does not assert raw data are unpublished. The user expressly instructed: “Include the published scores with fallback flags”. This is an explicit exception to the usual raw-value preference and conditional fallback eligibility. Every indicator has a visible framework Footnotes flag and is identified in current Comments and this report. All 70 series have type=score, min=0 and max=100; no score-scale prose was added to explorer_unit, and no raw unit is claimed. Source missing observations remain n/a rather than being imputed.

Affected saved indicator codes: 1.1.1, 1.1.2, 1.1.3, 1.1.4, 1.1.5, 1.1.6, 1.2.1, 1.2.2, 1.2.3, 1.2.4, 1.3.1, 1.3.2, 1.3.3, 1.3.4, 2.1.7, 2.1.2, 2.1.3, 2.1.5, 2.1.6, 2.2.1, 2.2.6, 2.2.4, 2.2.7, 2.3.1, 2.3.5, 2.3.3, 2.3.6, 3.1.1, 3.1.2, 3.1.3, 3.1.4, 3.2.1, 3.2.2, 3.2.3, 3.2.4, 3.2.5, 3.3.1, 3.3.2, 3.3.4, 3.3.5, 4.1.7, 4.1.4, 4.1.8, 4.1.6, 4.2.1, 4.2.2, 4.2.3, 4.2.4, 4.3.1, 4.3.2, 4.3.3, 4.3.4, 4.3.5.

## Framework identity and pruning

Twelve base-only definitions are removed by identity, not merely because values are blank. Seven new measures receive unique stable codes and full green rows. Continuing measures retain supported base codes even when their 2025 publication numbers moved. New publication numbers are not allowed to attach different measures to old stable identities. Source labels “Government promotion of emerging technologies” and “Domestic market scale” are treated as supported wording changes for the continuing base concepts, with their stable codes retained. Detailed numbering differences are explicit below; this does not silently assume every same-numbered leaf remained the same measure.

| Removed stable code | Removed name | Reason |
| --- | --- | --- |
| 2.1.1 | Active Mobile Broadband Subscriptions Count | Absent by metric identity from the 2025 source framework |
| 2.1.4 | Tertiary enrollment | Absent by metric identity from the 2025 source framework |
| 2.2.2 | GERD financed by business enterprise | Absent by metric identity from the 2025 source framework |
| 2.2.3 | Knowledge intensive employment | Absent by metric identity from the 2025 source framework |
| 2.2.5 | GERD performed by business enterprise | Absent by metric identity from the 2025 source framework |
| 2.3.2 | Publication and use of open data | Absent by metric identity from the 2025 source framework |
| 2.3.4 | R&D expenditure by governments and higher education | Absent by metric identity from the 2025 source framework |
| 3.3.3 | Availability of local online content | Absent by metric identity from the 2025 source framework |
| 4.1.1 | High-tech and medium-high-tech manufacturing | Absent by metric identity from the 2025 source framework |
| 4.1.2 | High-tech exports | Absent by metric identity from the 2025 source framework |
| 4.1.3 | PCT patent applications | Absent by metric identity from the 2025 source framework |
| 4.1.5 | Prevalence of gig economy | Absent by metric identity from the 2025 source framework |

| New stable code | 2025 source code | New measure |
| --- | --- | --- |
| 2.1.7 | 2.1.1 | Mobile broadband internet traffic within the country |
| 2.2.6 | 2.2.2 | Number of venture capital deals invested in AI |
| 2.2.7 | 2.2.4 | Public cloud computing market scale |
| 2.3.5 | 2.3.2 | Data Capabilities |
| 2.3.6 | 2.3.4 | Gross expenditure on R&D |
| 4.1.7 | 4.1.1 | ICT patent applications |
| 4.1.8 | 4.1.3 | Technology-enabled work flexibility |

| 2025 publication code | Saved stable code | Current measure |
| --- | --- | --- |
| 2.1.1 | 2.1.7 | Mobile broadband internet traffic within the country |
| 2.1.4 | 2.1.5 | Adult literacy rate |
| 2.1.5 | 2.1.6 | AI talent concentration |
| 2.2.2 | 2.2.6 | Number of venture capital deals invested in AI |
| 2.2.3 | 2.2.4 | Annual investment in telecommunication services |
| 2.2.4 | 2.2.7 | Public cloud computing market scale |
| 2.3.2 | 2.3.5 | Data Capabilities |
| 2.3.4 | 2.3.6 | Gross expenditure on R&D |
| 3.3.3 | 3.3.4 | Gender gap in Internet use |
| 3.3.4 | 3.3.5 | Rural gap in use of digital payments |
| 4.1.1 | 4.1.7 | ICT patent applications |
| 4.1.2 | 4.1.4 | Domestic market scale |
| 4.1.3 | 4.1.8 | Technology-enabled work flexibility |
| 4.1.4 | 4.1.6 | ICT services exports |

All 17 aggregate nodes remain. All current indicator ancestors are retained. Data headers, parents, sibling order, counts, named ranges and level selection were reconciled. Category assignments refer only to retained index/pillars and remain unchanged. Current Comments list every removed code/name/reason and all new definitions. Old Comments body entries were cleared, and no unused red row remains.

## Findings and disposition

### NRI-001 — critical — fixed

Scope: data; TTO country / 17 aggregate scores.

Classification: converter error.

Original / finding: "Trinidad and Tobago omitted; only 126 economies".

Expected / action: Restore TTO and all 127 supplied economies.

Evidence: NRI 2025!A103:X103; full source-cell evidence in value-comparison.json.

### NRI-002 — error — fixed

Scope: data; 53 indicator series / 6,731 slots.

Classification: converter scope omission / user exception.

Original / finding: "No indicator scores exported".

Expected / action: Add 6,025 numeric scores and preserve 706 source n/a cells under explicit user request for flagged normalised scores.

Evidence: Source AK:CK contains scores; CL:EL contains ranks; direct typed full comparison.

### NRI-003 — error — fixed

Scope: framework; 12 obsolete definitions, seven new measures, 14 source-to-stable code differences.

Classification: converter framework omission.

Original / finding: "The old 58-indicator structure was left unchanged".

Expected / action: Remove 12 unused identities, add seven genuinely new measures in green, retain continuing stable codes, record numbering crosswalk.

Evidence: Source row 1 names and row 2 codes must be assessed together; guide code-match assumption is not true for every indicator identity.

### NRI-004 — error — fixed; raw availability remains unresolved

Scope: framework; 53 indicator types/scales/notes.

Classification: metadata omission / source limitation.

Original / finding: "Types and bounds absent; no fallback disclosure".

Expected / action: type=score,min=0,max=100 and visible indicator flags. Do not label normalised scores as raw units or assert raw values are unpublished.

Evidence: Published 0–100 scores; user explicitly authorised them despite unresolved raw availability.

### NRI-005 — error — fixed

Scope: levels!C5.

Classification: converter omission.

Original / finding: "Indicator level not selected".

Expected / action: Select Indicator level to match the reviewed data.

Evidence: All 53 indicator series are included under current user instruction.

### NRI-006 — error — fixed

Scope: indice!L2:M2.

Classification: converter metadata omission.

Original / finding: "58 indicators / 126 entities".

Expected / action: 53 indicators / 127 economies.

Evidence: Complete source hierarchy and country inventory; official publisher scope.

### NRI-007 — warning — fixed

Scope: indice!H2:J2.

Classification: inherited stale/incomplete metadata.

Original / finding: "2023 report URL, generic data URL, no current JRC audit URL".

Expected / action: Current official 2025 report/dataset and verified JRC145916 record; native links agree with text.

Evidence: Publisher homepage report link and official JRC repository record.

### NRI-008 — warning — fixed

Scope: Comments; named/validation references.

Classification: converter omission.

Original / finding: "No current audit notes; framework ranges not reconciled".

Expected / action: Fresh current notes with all removed codes/names/reasons, additions, numbering crosswalk and fallback scope; named range ends at row 71.

Evidence: Explicit current-run Comments and pruning instructions.

### NRI-009 — warning — fixed

Scope: data scaled!C3:D3; countries!M2.

Classification: inherited template defect.

Original / finding: "Two obsolete #REF! examples and blank VLOOKUP error risk".

Expected / action: Clear broken examples, keep source values unscaled and guard blank lookup input.

Evidence: Same issues in base; separate in-memory blank/TTO lookup test.

### NRI-010 — warning — fixed

Scope: Native template package.

Classification: converter preservation error.

Original / finding: {"retained_base_annotations": 40, "original_export_annotations": 40, "restored_parts": ["xl/drawings/drawing1.xml", "customXml/_rels/item3.xml.rels", "customXml/_rels/item2.xml.rels", "customXml/_rels/item1.xml.rels", "customXml/itemProps1.xml", "customXml/item1.xml", "customXml/itemProps2.xml", "customXml/item3.xml", "customXml/item2.xml", "customXml/itemProps3.xml"]}.

Expected / action: Restore native custom XML and drawing; preserve all annotations, original styles and validations around authored edits.

Evidence: Independent ZIP inventory; native annotations/drawing/custom XML retained byte-for-byte.

### NRI-011 — warning — source limitation; excluded, not edited

Scope: Source auxiliary T1 NRI R&S; auxiliary table titles.

Classification: inherited source support content.

Original / finding: "508 broken-reference formulas; obsolete 2024 headings".

Expected / action: Exclude auxiliary presentation/rank sheets as guide requires. Preserve raw source unchanged.

Evidence: All 12 sheets inspected; authoritative NRI 2025 has no formulas/errors.

### NRI-012 — warning — disclosed user-authorised exception

Scope: Raw base-indicator values and units.

Classification: source availability.

Original / finding: "Not supplied and public availability not established".

Expected / action: Include published normalised scores only under the explicit user exception, visibly flagged; no non-publication claim.

Evidence: User answer: Include the published scores with fallback flags. No raw fields in supplied source workbook..

### NRI-013 — informational — verified

Scope: Original 2,142 numeric scores.

Classification: completed check.

Original / finding: "All exported values match source exactly; zero extra values or duplicate observations".

Expected / action: Retain full precision; format readable two-decimal display without rounding stored values.

Evidence: Exact keyed independent source comparison across every original value.

### NRI-014 — informational — verified unchanged

Scope: indice!K2.

Classification: protected metadata.

Original / finding: "Original description retained".

Expected / action: Never update indice.description; saved value equals original export exactly.

Evidence: Explicit user instruction and saved typed comparison.

## Preservation and verification

- All eligible source scores and n/a markers were freshly extracted from original cells after saving and reconciled with every saved keyed observation. No missing, mismatched, extra or duplicate observation remains.
- All 70 codes, parent chains, cycles, level vocabulary, sibling sequences, selected levels, 53 fallback flags, structured 0–100 scales, seven green rows, twelve removals and absence of stale category references were verified.
- indice.description is exactly unchanged from the original Python export. Other unrelated typed cells equal the native base. Source/base/original/guide SHA-256 hashes remain unchanged and producer reports are preserved.
- Native drawing/custom XML, all 40 cell annotations, intended template styles, validations and relationships were preserved. Seven green styles and readable numeric display formatting were added without replacing the native style table.
- Native hyperlink text and target agree for the current report, dataset and JRC audit links. Named ranges now end at framework row 71 and levels row 5.
- ZIP integrity, every XML part and every internal relationship target passed. Automatic except data tables and iterative calculation are set with 100 iterations and maximum change 0.001.
- The unused lookup helper was checked in memory for blank input and Trinidad and Tobago. Changed data, framework, scales/flags, metadata, Comments and level selection were rendered for visual inspection. Worksheet schema order/error-cache and formula checks are run separately.
- Native Microsoft Excel reopening and recalculation were not performed. Artifact rendering, typed-reader reopening, formula checks and ZIP integrity do not prove native Excel behaviour.

Base release counts: {"2023": 134}. Overlapping base/source numeric differences: 0. The current source has only 2025; no old base release was silently carried forward.

## Producer claim assessment

The producer’s 2,142 numeric scores are all correct. Its warning correctly identified TTO as skipped, but TTO is a valid supplied country and present in the base lookup. The indicator mismatch warning identified a real framework change but left all 53 current indicators unprocessed. Rank exclusions were correct. A valid/PASS claim did not establish completeness, current framework consistency, or native template preservation.

## Evidence files

- audit.json: original counts, hashes, mapping changes and saved-copy verification.
- issues.json: complete machine-readable findings.
- mapping.json and value-comparison.json: all source-column identities, numbering crosswalks, removed/new definitions and every observation comparison with source cell evidence.
- verification.json: independent saved-file checks and native-feature preservation.
- base-source-differences.json: overlapping base/source differences, if any.
- engine-checks.json: in-memory blank/populated country lookup checks.

## Official references

- https://networkreadinessindex.org/ — 2025 composite structure and current report link.
- https://networkreadinessindex.org/country/united-states-of-america/ — 2025 score/rank hierarchy and current indicator names.
- https://networkreadinessindex.org/nri-2025-press-release/ — 127 economies and 53 indicators.
- https://download.networkreadinessindex.org/reports/data/2025/nri-2025.pdf — report linked by publisher; direct PDF fetch unavailable in the browsing tool.
- https://publications.jrc.ec.europa.eu/repository/handle/JRC145916 — verified official 2025 statistical audit record.
