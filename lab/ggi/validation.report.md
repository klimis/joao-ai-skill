# GGI independent validation — 11 December 2026

**Original export: all data observations pass; metadata and formatting corrections required. Reviewed export: corrected and reconciled, with the SL3 unit ambiguity and source limitations documented.**

## Inputs and scope

The requested files are in `lab/ggi`. The base is `data-hub_index_scoreboard_template_Green Growth Index 2025.xlsx`; the reviewed output retains the requested name `data-hub_index_scoreboard_template_Green Growth Index 2025_newversion.xlsx`. Sources are `indicator_data_small.csv`, `indicator_definition.csv` and `GGIndex_data_input.csv`. No local guide/readme/instruction file was present. No other dataset was used for observations.

The original export was preserved as `tests/validation_20261211/original-export.xlsx` before editing. Input and original-export hashes are in `input-hashes.json`; they were verified before replacing only the named review export. The source definitions and observations were independently inspected and reconciled before consulting prior converter scripts/reports.

The template instructions were read, with current shared methodology taking priority over older aggregate-only text. This is a composite index: 48 base indicators aggregate into 16 pillars, four dimensions and GGI. CSV Category maps to the template Pillar level, Variable=Index maps to GGI, and all other published codes map identically. Indicator parents and dimensions agree with the definition CSV and template.

## Complete data reconciliation

| Measure | Count |
| --- | ---: |
| Raw source records / verified numeric raw values | 294,296 |
| Aggregate source records | 81,344 |
| Verified numeric aggregate scores | 63,656 |
| Overall GGI scores within aggregate values | 2,624 |
| Dimension/pillar scores within aggregate values | 61,032 |
| All source observation keys checked | 375,640 |
| Numeric values matched exactly | 357,952 |
| Explicit source blanks matched as n/a | 17,688 |
| Missing source keys / numeric mismatches / extra numeric values | 0 / 0 / 0 |
| Duplicate or conflicting source/output keys | 0 |
| Country/territory identifiers | 250 |
| Country–year rows | 15,206 |
| Framework nodes / exported series | 69 |

Raw indicator years span 1961–2025. Aggregate series span 2010–2025. All 48 base indicators and all 21 required aggregate series are present, including GGI, four dimensions and 16 pillars. There are no all-n/a series. All 69 current framework nodes are used, so there are no additions, removals or new-component green highlights. Actual time-series years are preserved; they are not replaced with the edition year.

The aggregate file lists 246 entities for category/dimension tables, of which 227 have numeric aggregate observations somewhere in the supplied series. Overall GGI scores cover 164 countries. The `indice.number entities` value of 250 refers to the union of entities in the delivered data, including raw indicator coverage; it must not be interpreted as the count ranked by the overall index.

Values were compared by canonical country/year/component keys, with zero numeric tolerance after parsing the CSV decimal strings as floats. Numeric text, shifted rows/columns, signs, precision, zeros, missing values and source-to-export/export-to-source coverage were checked. The saved candidate was independently reopened and all 375,640 explicit source keys were checked again. Unsupplied grid combinations remain n/a; no stale base values or invented aggregates are present.

## Methodology and metadata

GGI, dimension and pillar scores correctly use `type=score, min=1, max=100`, with positive direction. This published performance scale is confirmed by GGGI Technical Guideline No. 9, Box 3.3. Raw indicators keep their own measurement units and source Impact direction; no normalized-score fallback is used. Native source indices and scores such as the logistics measure are raw inputs to GGI, not substituted GGI-normalized observations. No data are rescaled or recomputed.

All parent links resolve, sibling order is consecutive within each parent, and no hierarchy cycles exist. Codes, levels, parent relationships, indicator counts and selected levels are preserved. The `indicators` named range now ends at framework row 70; `levels` ends at row 5; framework validation ranges end at row 70. All source target-basis footnotes remain, with the current GB2, SL3 and GT3 notes appended.

The 2025 edition is stored consistently in `framework.year_reference`; this reference metadata does not change observation years. `indice.description` is exactly preserved from the original export. Rank columns and administrative fields are not imported as indicator data. The source Imputed and Corrected flags are retained in the audit evidence without adding schema-breaking data columns.

## Findings

### M01 — error: indice!M2

Origin: Inherited metadata not refreshed.
Actual: 242.
Expected: 250.
Evidence: Source union and saved data contain 250 distinct country/territory identifiers. Overall GGI coverage is separately documented as 164 countries.
Status: **fixed**.

### M02 — error: framework!F3:F70

Origin: Inherited base hierarchy metadata.
Actual: Global sequence 2–69.
Expected: Consecutive sibling order within each parent.
Evidence: Framework order header annotation explicitly defines order within parent. All 68 non-root values corrected; codes and parents unchanged.
Status: **fixed**.

### M03 — warning: framework!P3:P22

Origin: Inherited metadata not refreshed.
Actual: 2024.
Expected: 2025.
Evidence: The aggregate CSV contains annual scores through 2025 and the index edition is 2025. All 20 dimensions/pillars updated; P2 converted from text 2025 to numeric 2025. Historical years in data are preserved.
Status: **fixed**.

### M04 — error: framework!N63:O63, GB2

Origin: Source metadata defect copied faithfully.
Actual: Percent.
Expected: Ratio.
Evidence: indicator_definition.csv calls GB2 a maximum male–female/female–male ratio and gives a target of 1. Official 2025 Metadata Report §4.5 explicitly gives Unit: Ratio. Values remain unchanged.
Status: **fixed**.

### M05 — informational: data: 43 XKX country-year rows

Origin: Unnecessary export highlighting.
Actual: Yellow highlight solely because Kosovo is absent from the older lookup.
Expected: Ordinary data-row formatting.
Evidence: User-approved Kosovo identifier rule. All 3,053 cells in 43 rows now use their equivalent neutral style. Country identifiers and observations were already canonical XKX and remain unchanged; Kosovo is not reported as an invalid or unmapped country.
Status: **fixed**.

### M06 — warning: framework!K52, GT3

Origin: Source metadata typo copied faithfully.
Actual: ttps://www.waterfootprintassessmenttool.org/....
Expected: https://www.waterfootprintassessmenttool.org/....
Evidence: Corrected only the missing protocol letter. The combined source URL text and published unit are otherwise retained.
Status: **fixed**.

### M07 — warning: framework!B2:E22

Origin: Inherited template layout.
Actual: Aggregate descriptions clipped on single-line rows.
Expected: Wrapped text with fitted row heights.
Evidence: Rendered original and authored metadata views show the clipping and correction. Raw values and unrelated layouts are preserved.
Status: **fixed**.

### M08 — informational: Comments!A3:S16

Origin: Current audit requirement.
Actual: Earlier conversion comments.
Expected: Current validation findings and source limitations.
Evidence: Current notes replace the previous body; title, instruction row and native annotations remain. No framework additions or removals; all 69 nodes are current and all 69 data series have numeric values.
Status: **refreshed**.

### S01 — warning: SL3: framework!N31:O31,X31

Origin: Conflicting published source metadata.
Actual: Description LSU/ha; Unit percent of ruminant livestock population.
Expected: Publisher clarification required.
Evidence: The local definition CSV description says LSU/ha while its Unit field says percentage. Official 2025 metadata §1.9 says percentage, but the Technical Guideline Annex 2 labels livestock units per hectare. No unit conversion is invented; workbook footnote and Comments flag the ambiguity.
Status: **unresolved; supplied unit retained**.

### S02 — warning: All 48 indicator_definition.maxYear entries

Origin: Source coverage metadata limitation.
Actual: 2024.
Expected: Raw CSV includes 8,866 observations dated 2025.
Evidence: 2025 raw rows: 7,580 Imputed=TRUE and 1,286 not imputed, including 82 Corrected=TRUE. The metadata end year is not used to discard supplied observations. Raw years span 1961–2025.
Status: **documented; source values retained**.

### S03 — warning: ATA, BES, CUW, SXM

Origin: Template country-lookup coverage.
Actual: Not present in the supplied country lookup.
Expected: Preserve source identifiers and values.
Evidence: The supplied inputs include these four identifiers; their original export rows are retained. The accepted XKX identifier is excluded from this lookup warning.
Status: **documented; existing yellow highlight retained**.

### S04 — informational: Raw indicator_data_small.csv

Origin: Source quality flags.
Actual: 77,844 imputed; 24,082 corrected; 1,536 both.
Expected: Preserve publisher flags and supplied values.
Evidence: No new imputation or correction was performed by this audit. All original raw numeric values match the CSV. Flag counts and per-series coverage are in mapping.json and audit evidence.
Status: **documented**.

### H01 — warning: data scaled!C3:D3

Origin: Inherited base helper defect.
Actual: Broken #ref! formulas.
Expected: Deprecated helper must not be used.
Evidence: Identical in base and original export. Entire data scaled worksheet remains byte-identical. Current import data and aggregate scores do not depend on these formulas.
Status: **unresolved outside import data**.

### V01 — limitation: Native Excel open/repair check

Origin: Execution environment.
Actual: Not performed.
Expected: Native application verification if needed.
Evidence: ZIP/XML integrity, typed reopening, complete value reconciliation, native-part preservation, scoped formula scans and rendered metadata views were checked. No claim is made about a native Excel opening test.
Status: **not tested**.

## Preservation and saved-file checks

All 1,079,698 original data-cell payloads are unchanged. Only the 3,053 Kosovo cell style references changed; the 43 affected rows use neutral counterparts that preserve their other style properties. All country/year keys and numeric values remain exact.

All unchanged worksheet parts are byte-for-byte identical: ReadMe, developers, categories, levels, data scaled, breakdowns, Help with data types, help with categories, countries, (list). Native relationships, hyperlinks, cell comments and threaded comments remain unchanged. The four changed worksheets are framework, indice, Comments and data (formatting only). ZIP integrity and parsing of all XML and relationship parts passed.

Scoped formula/package checks:

```text
Formula checks passed (0 declared Active Selection ranges).
Worksheet order and error-cache checks passed (14 worksheet parts checked).
```

Visual review checked the corrected hierarchy, readable aggregate descriptions, GB2 units, entity count and current Comments. The final review preserves the existing template design. The SL3 ambiguity and deprecated helper errors remain explicitly documented; native Excel opening was not tested.

## Evidence files

- `summary.json` and `saved-summary.json`: independent original and saved observation checks.
- `observation-issues.json` and `saved-observation-issues.json`: complete numeric/key exceptions (empty discrepancy lists).
- `mapping.json`: identity mapping, source definitions, per-series counts and source flag counts.
- `quality-flags.json`: source Imputed/Corrected flags counted by indicator and year.
- `issues.json`: complete metadata, formatting, source limitation and verification findings.
- `verification.json`: preservation and saved-copy checks.
- `input-hashes.json`: source/base/original export hashes.

## Official references

- [GGGI Technical Guideline No. 9](https://greengrowthindex.gggi.org/wp-content/uploads/2026/01/GGGI-Technical-Guideline-No.-9_Index-2.0-methods_one-page-format.pdf), December 2025: performance scoring and aggregation; Annex 2 SL3 unit label.
- [Green Growth Index 2.0 2025 Metadata Report](https://greengrowthindex.gggi.org/wp-content/uploads/2026/01/METDATA-GREEN-GROWTH-INDEX-2.0-2025-spread.pdf): GB2 ratio in §4.5, SL3 percentage wording in §1.9, GT3 published unit in §3.6.
