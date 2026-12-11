# GOCI independent audit — output/v3

**Original export: critical coverage error. Reviewed copy: corrected and fully reconciled to the supplied source.**

The highest numeric output version was v3. Its original export.xlsx was audited; v1/v2 and prior reviews were not used as the original. The local guide requires 2025_dataset, 2023_dataset and 2021_dataset and all source components. Its statement that v2 is fine for CR/CM/CA/RE was treated as context, not proof. The non-data introduction sheet was read for scope and edition evidence. No raw input, base, original export or producer report was changed.

## Complete comparison

| Measure | Original v3 | Reviewed copy |
| --- | ---: | ---: |
| Countries per release | 185 | 193 |
| Country/year rows | 555 | 579 |
| Published numeric observations | 18,870 | 19,686 |
| Numeric observations matching source | 18,870 | 19,686 |
| Missing published numeric observations | 816 | 0 |
| Incorrect existing numeric observations | 0 | 0 |
| Intentional historical n/a cells | 1,110 | 1,158 |
| Source series across releases | 36 | 36 |

The original has 19,980 matched slots when its 1,110 n/a cells are included. There are 864 missing country/year/series slots: 816 numeric values and 48 historical n/a slots. The reviewed table has 20,844 slots in total. Numeric comparisons use exact equality at the source precision; no rounding, rescaling or recomputation was applied.

Missing countries restored: Democratic Republic of the Congo (COD), Republic of the Congo (COG), Federated States of Micronesia (FSM), Republic of Korea (KOR), Saint Lucia (LCA), North Macedonia (MKD), Democratic People’s Republic of Korea (PRK) and Eswatini (SWZ). Reviewed aliases include punctuation variants in the 2023 sheet.

## Findings and disposition

### GOCI-001 — critical — fixed

Scope: {"countries": ["COD", "COG", "FSM", "KOR", "LCA", "MKD", "PRK", "SWZ"], "country_count": 8, "country_year_rows": 24, "missing_slots": 864, "missing_numeric": 816}. Classification: converter error.

Original / finding: Only 185 of 193 source countries were exported.

Expected / correction: Restore all 193 countries in each release using reviewed aliases, without changing source inputs.

Evidence: {"COD": ["Congo, Dem. Rep.", "2025_dataset!B7"], "COG": ["Congo, Rep.", "2025_dataset!B8"], "FSM": ["Micronesia (Federated States of)", "2025_dataset!B189"], "KOR": ["Korea, Rep.", "2025_dataset!B102"], "LCA": ["St. Lucia", "2025_dataset!B66"], "MKD": ["North Macedonia", "2025_dataset!B146"], "PRK": ["Korea, DPR", "2025_dataset!B101"], "SWZ": ["eSwatini", "2025_dataset!B30"]}

### GOCI-002 — informational — verified

Scope: {"checked_slots": 19980, "numeric_values": 18870}. Classification: completed check.

Original / finding: All existing observations match independent source mapping, including private-sector versus foreign actors.

Expected / correction: Preserve the values; restore the omitted countries.

Evidence: Complete typed source/export comparison in value-comparison.json.

### GOCI-003 — error — fixed

Scope: framework!P3:Q38. Classification: inherited base defect.

Original / finding: The declared minimum is 0 for 36 exported series.

Expected / correction: Use type=score, min=1, max=10 for every published aggregate or indicator score.

Evidence: Official methodology and scoring thresholds specify 1-10, not 0-10.

### GOCI-004 — error — fixed

Scope: {"sheet": "framework", "indicator_rows": 32}. Classification: metadata omission / source limitation.

Original / finding: Variable type is empty for all 32 leaf score series; no score-fallback disclosure.

Expected / correction: Set type=score and flag published expert-assessment score use in Footnotes and refreshed Comments. Do not invent counts, currency units or raw quantitative observations.

Evidence: Source workbook publishes scores only. Publisher methodology defines leaf ratings through expert assessments; no separate raw quantitative series is supplied in the published Index dataset.

### GOCI-005 — error — fixed

Scope: levels!C5. Classification: converter error.

Original / finding: None

Expected / correction: x

Evidence: The guide explicitly requests all remaining source/framework indicators. Data already contains the 32 indicator codes, so the level selector must agree.

### GOCI-006 — error — fixed

Scope: indice!M2. Classification: converter error.

Original / finding: 185

Expected / correction: 193

Evidence: 193 unique reviewed ISO3 entities occur in every source sheet.

### GOCI-007 — error — fixed

Scope: indice!H2. Classification: converter error.

Original / finding: https://ocindex.net/assets/downloads/2023/english/global-ocindex-report.pdf

Expected / correction: 2025 official report URL

Evidence: The latest source edition is 2025, but the report field still links to the 2023 report.

### GOCI-008 — error — fixed

Scope: framework!F2:F38. Classification: inherited base defect.

Original / finding: Global row order rather than sequential sibling order.

Expected / correction: Use within-parent order, aligned with the latest source order while retaining stable codes.

Evidence: The native framework F1 comment defines order inside each parent; 2025 source order places Foreign actors before Private sector actors.

### GOCI-009 — warning — fixed

Scope: Comments body. Classification: converter error.

Original / finding: No current source limitations or review notes are recorded.

Expected / correction: Clear previous body entries and write useful current notes: restored countries, corrected actor mapping, score fallback, historical coverage and structural root. No unused components require removal.

Evidence: Explicit user instruction to refresh Comments for the current run.

### GOCI-010 — informational — documented structural root

Scope: framework!A2:U2 (GOCI root). Classification: source methodology.

Original / finding: The root is a structural label, not a published overall numeric series.

Expected / correction: Keep it because it is a required ancestor of CR and RE; clear its score type/direction and explain no combined overall score is published. Do not invent a GOCI data column.

Evidence: Source provides separate criminality and resilience results; no GOCI overall score header.

### GOCI-011 — informational — documented historical availability

Scope: {"release": 2021, "codes": ["CM_11", "CM_12", "CM_13", "CM_14", "CM_15", "CA_4"], "slots": 1158}. Classification: source coverage.

Original / finding: Six current indicator series are absent from the 2021 source edition.

Expected / correction: Keep n/a for these 2021 slots; retain the components because they have 2023 and 2025 observations.

Evidence: Complete source header inventory, not individual blank cells.

### GOCI-012 — warning — fixed

Scope: data scaled!C3:D3. Classification: inherited base defect.

Original / finding: [["data scaled", "C3", "=('data scores'!#ref!/MAX('data scores'!#ref!))*100"], ["data scaled", "D3", "=('data scores'!#ref!/MAX('data scores'!#ref!))*100"]]

Expected / correction: Clear the two obsolete broken scaling formulas, keep the legacy instruction tab, preserve unscaled published observations.

Evidence: The same broken examples exist in the base.

### GOCI-013 — warning — fixed

Scope: countries!M2. Classification: inherited base defect.

Original / finding: The unused VLOOKUP helper has no blank-input guard.

Expected / correction: Use IF(L2="","",VLOOKUP(...)) so an empty helper input does not produce #N/A.

Evidence: Original/base countries M2 formula and blank L2.

### GOCI-014 — warning — fixed

Scope: data header order. Classification: converter error.

Original / finding: Leaf codes are sorted lexically (e.g. CM_1, CM_10, ..., CM_2).

Expected / correction: Use framework order by level and supported sibling order, not string sorting.

Evidence: Base ReadMe requires framework order and the latest source specifies component order.

### GOCI-017 — warning — fixed

Scope: framework!B35 (RE_9). Classification: inherited naming difference.

Original / finding: Economic regulatory environment

Expected / correction: Economic regulatory capacity

Evidence: The source header in all three releases and the publisher methodology use capacity; the base description identifies the same regulatory-capacity concept. Retain the stable RE_9 code.

### GOCI-018 — informational — resolved scope explanation

Scope: Published coverage references. Classification: source methodology.

Original / finding: The supplied workbook covers 193 UN member states; methodology describes 194 research profiles.

Expected / correction: Retain the complete 193-country supplied scope. The additional research profile is Kosovo, which the methodology explicitly excludes from platform analysis. Do not invent or import out-of-scope observations.

Evidence: Official methodology p.34 note 2 explains the coverage distinction.

### GOCI-015 — warning — disclosed source limitation

Scope: Source base-indicator measurements. Classification: source limitation.

Original / finding: Separate raw quantitative measurements are not available in the published Index score dataset.

Expected / correction: Retain the publisher expert-assessment ratings as explicitly flagged score fallbacks. They are not counts or direct measurements and are not rescaled in this review.

Evidence: Official dataset description and methodology: ratings are assigned through independent expert scoring and calibration.

### GOCI-016 — warning — fixed

Scope: Native template package. Classification: converter error.

Original / finding: {"base_custom_xml_parts": 9, "export_custom_xml_parts": 0, "base_drawing_part": "xl/drawings/drawing1.xml", "export_drawing_part_missing": true, "preserved_cell_annotations": 40}

Expected / correction: Preserve the base native drawing/custom XML package around reviewed edits. Do not equate part renumbering with lost cell annotations; all 40 were retained by the producer.

Evidence: Independent ZIP part inventory and typed annotation comparison.

## Methodology and framework decisions

This is a composite index with separate criminality and resilience results. The GOCI root is retained as a necessary structural ancestor; it is not an unused component and has no invented overall data series. All 37 framework components are required, so no components were removed or marked red and none are new/green. Current Comments explicitly records the zero-removal result. Stable project codes are preserved even where publisher ordinal numbers differ.

All 36 exported series have type=score, min=1 and max=10 in framework. Scores are not duplicated into the raw-unit field. The 32 leaf series are publisher expert-assessment ratings used as flagged score fallbacks because separate raw quantitative series are not supplied in the published Index score dataset. This does not claim that the ratings are counts or that a mathematical normalisation from raw quantities was performed. The four aggregates remain published scores.

The six series absent in 2021 are CM_11, CM_12, CM_13, CM_14, CM_15 and CA_4. Their 2021 cells remain n/a. All have later-year observations and were not pruned. The root, source coverage, fallback codes and historical limits are explained in refreshed Comments rather than appending to an earlier review.

The 194 research profiles in the methodology are consistent with the dataset/platform covering 193 UN member states: methodology note 2 explains the additional Kosovo research profile. No external country observations were added. Any applicable saved Kosovo lookup identifiers use XKX.

## Preservation and verification

- Source, base, original export and guide hashes are unchanged; SHA-256 values are in audit.json.
- Every source observation was freshly reread after saving, and every saved key/value, type and intentional n/a was reconciled. There are no duplicate, missing, mismatched or extra numeric observations.
- All 37 framework codes, parent chains, within-parent orders, level selectors, score types/bounds and 32 fallback flags were checked. No orphan/cycle or stale unused-component reference remains.
- The native base package was preserved around Artifact Tool-authored edits. All 40 cell annotations, native drawings, custom XML, styles and relationships were retained/restored. Part renumbering in the producer export was not mistaken for annotation loss.
- Unrelated ReadMe, developer, category, breakdown and help content was preserved. The report URL was updated, obsolete broken scaling examples cleared, and the unused country lookup was guarded for blank input. Source values were not rescaled.
- ZIP/XML integrity and every internal relationship target were checked. Sheet element-order and formula checks were run separately. Calculation mode is Automatic except data tables, with iteration enabled (100 iterations, 0.001 maximum change).
- Changed data, framework scale/fallback fields, metadata, levels and Comments were rendered for visual inspection. An in-memory calculation check tested the blank and populated country lookup without altering the delivered file.
- Native Microsoft Excel reopening/recalculation was not performed. Artifact rendering, typed-reader reopening, formula checks and ZIP checks do not prove native Excel application behaviour.

Overlapping base/source numeric differences: 0. Detailed evidence, if any, is in base-source-differences.json. The supplied current source remains authoritative; input base values were not overwritten.

## Producer checks

Producer correctly warned about eight unmapped countries but still delivered a reduced export. Existing exported numeric values are independently verified. Claims of a valid export do not establish completeness.

## Evidence files

- value-comparison.json: all original-export comparisons, including source cell evidence and omitted observations.
- mapping.json: independent release-specific source-header to stable-code mapping.
- issues.json: complete findings, scopes, severity and status.
- verification.json and package-preservation.json: saved-copy checks and native-feature preservation.
- inspection-independent.json, audit.json and the run scripts: full inspection, hashes, guide rules and reproducible audit/correction evidence.

## Official references

- https://ocindex.net/assets/downloads/english/ocindex_methodology.pdf — Published 1-10 scales, scoring method, component structure and current regulatory-capacity name.
- https://ocindex.net/downloads — Published dataset is a breakdown of Index scores; latest report and supplementary methodology links.
- https://ocindex.net/report/2025/ — Current report URL.
