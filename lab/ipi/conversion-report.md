# IPI conversion

Created `data-hub_Public Integrity_index_2024_newversion.xlsx`. Both input workbooks are unchanged.

## Scope and guide

Read `guide.txt` in full. It requires reviewing new and removed framework components. Applied this to the union of all six source edition sheets and the CODEBOOK, following REUSABLE_TASK.md. The base uses `data scores`, not `data`, so the exporter was adapted for this index. Index and Component are selected in levels; raw Indicator is not selected and no raw indicator observations are provided.

Imported 686 country/year records covering 120 distinct countries:

| Edition | Countries |
|---|---:|
| 2015 | 109 |
| 2017 | 109 |
| 2019 | 116 |
| 2021 | 114 |
| 2023 | 119 |
| 2025 | 119 |

## Framework

Retained all 17 existing framework nodes. The six current components appear in the later source sheets and their underlying indicators are explicitly described by the CODEBOOK. No base component is unsupported by the imported source union, so no red removal marks are justified.

Added two components in green across all framework fields: C7 Administrative Burden and C8 Trade Openness. These are historical components in 2015, 2017 and 2019, not additional components of the latest edition. They remain distinct from C2 Administrative Transparency and C3 Online Services. All four series are retained across editions, with n/a where a component is not part of that edition. The framework now contains 19 nodes and data scores contains nine score series.

Mapped 2025 Online Service to C3 Online Services and Press Freedom to C6 Freedom of the Press, using the source/codebook context. E-citizenship is a capitalization variant of C5. Existing descriptions, stable codes and unrelated metadata were preserved.

## Source corrections and exclusions

- Used **2023 for every row of the 2023 source sheet**, as explicitly confirmed by the user. Its year column contains an erroneous sequence through 2140. The old base labels those scores 2024; this does not create a separate 2024 edition in the export.
- Filled the two blank 2019 year cells for Zambia and Zimbabwe from their edition sheet.
- Corrected the source code CVI for Côte d'Ivoire to CIV, supported by the country name and template country lookup. All exported country codes match the lookup.
- Converted 2023 decimal-comma text into numeric scores without rounding stored values.
- Excluded five trailing year-only rows in each of 2015 and 2017, and all formatted empty rows.
- Excluded demographic and economic covariates: life expectancy, schooling, income, population, urban population, region, income group, GDP and HDI. These are not IPI framework components in the CODEBOOK.

## Validation

Independently checked all 4,802 source observations and all 6,174 output score cells. The remaining 1,372 output cells are n/a for components absent in that edition. Verified country/year uniqueness, score bounds, year coverage, framework code uniqueness, parent validity and absence of cycles, new-component metadata, and green highlighting. All 116 cached 2019 IPI formulas were independently recomputed as the mean of their six components, matching within 1e-12.

Verified original-file SHA-256 hashes. Exactly three workbook parts changed: framework, data scores and styles; 64 unrelated workbook parts were preserved byte-for-byte. Existing framework named ranges and validations already cover the two additional rows. Rendered and reviewed the output score table and changed framework rows.

The standard same-year overlap comparison is empty because the base has 2024 only, while the confirmed source edition is 2023. A separate country/component comparison confirms that all 833 base scores exactly match the source's 2023 sheet within 1e-12. Existing data scaled #VALUE! errors, country-converter #N/A and unrelated template metadata remain unchanged. These do not affect the exported static score values.

Reproduce with `prepare-ipi.py 2023`, `export-ipi.ps1` using mapping.json, and `validate-ipi.py`. The per-index exporter is generated from the root exporter with narrowly scoped adaptations for the score sheet name, CODEBOOK-only framework presence and new-component metadata. Detailed evidence is in mapping.json, normalized.json, the output's JSON report and tests/validation.json.
