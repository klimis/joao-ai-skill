# MBI conversion

Created `data-hub_index_scoreboard_template_Mobile Connectivity Index 2024_newversion.xlsx` from the two original workbooks. Both inputs are unchanged.

- 174 countries, 2014–2025, 2,088 unique country/year rows.
- 48 components: 16 aggregate components plus all 32 level-4 indicators. 100,224 score cells: 96,517 numeric values and 3,707 source missing values represented as n/a.
- All 48 framework components retained. No new or absent components; no green/red changes required.
- Seven label updates (including whitespace): four basket names now specify 1GB/5GB, Penetration of mobile users becomes Mobile ownership, Adult literacy rate becomes Literacy, and trailing whitespace is removed from Content and Services. Stable codes and descriptions are retained.

## Rules and assumptions

No local guide was present. Applied REUSABLE_TASK.md, the template ReadMe, levels and the specific instruction in data A1 to use years as included in the scoreboard. The explicit follow-up request overrides the template default: exported Index, Enabler, Dimension and all 32 Indicator score columns. Marked Indicator as selected in levels C5. Source country, region and cluster labels are administrative fields; matched supplied ISO3 codes to countries D, with no aliases.

All three source tabs were inspected. Index Scores is the observation table; Data supplies the hierarchy and weights; Read me supplies documentation. The actual table contains 174 countries for 2014–2025. Its introduction instead states July 2025, 173 countries and 2014–2024, while the filename says 2026. The complete actual table was used. Publication/release metadata was not inferred from the filename: the unrelated indice metadata remains as in the base (2024).

Mobile Ownership exists at both dimension and indicator levels and was disambiguated by the source's aggregation blocks. The four basket mappings are confirmed by the base descriptions. Mobile ownership and Literacy retain existing codes based on their same parents and data sources; the mapping records this assumption without asserting broader methodological equivalence.

## Validation

Independent reading compared all 100,224 source values with normalized extraction and all 100,224 exported values directly with the source. Validated exact country/year coverage, uniqueness, numeric score bounds, selected levels, framework code uniqueness, parent validity and absence of hierarchy cycles. All passed.

The exporter compared 83,040 overlapping historical values across all source levels and found 37,155 source revisions, recorded with evidence in the JSON report. These differences are present in the source, not conversion errors. The original exporter verified preservation of 75 workbook parts; the level-4 addition also updates levels, leaving 74 unrelated parts preserved. Independent ZIP comparison confirmed that only levels, framework, data and styles changed. Input SHA-256 hashes remained identical before and after conversion.

Rendered the affected ranges and opened the saved output in Microsoft Excel successfully, without a repair warning. Excel displays the scores correctly at the template's original widths; the separate renderer clips General-format precision, so native Excel was used to resolve that preview discrepancy. Original template formatting and unrelated sheets are preserved.

Existing, unrelated template errors remain in data scaled C3:D3 (#REF!) and countries M2 (#N/A). The data scaled tab is explicitly reserved for IT. Neither affects the exported data or direct ISO3 lookup used here.

Reproduction from an absent output: run prepare-mbi.ps1, the root export-indicator.ps1 with mapping.json, include-indicators.py, then validate-mbi.py. Detailed verification is in tests/validation.json and the output's .report.json.

