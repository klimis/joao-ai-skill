# HPI conversion

Converted the supplied HPI public dataset into `data-hub_index_scoreboard_template_Happy Planet Index 2024 source_newversion.xlsx`. Despite its `source` filename marker, the data-hub workbook is the base template; its sheets and the local guide establish the roles unambiguously. Both original workbooks are unchanged.

## Guide and extraction

Read and applied `guide.txt` in full: use `1. All countries`; HPI from J, life expectancy from G, new Life satisfaction from H, new Ecological Footprint from I; include every year available through C5. The guide overrides the template's aggregate-only level selection.

The C5 validation uses the `years` name, which points to `Lookups!A2:A21`: 2006–2025. Verified all 620 component lookup formulas and all 155 country-key formulas on the selected sheet. Evaluated those exact XLOOKUPs for each of the 20 selector options against their `All Data` dependencies, without changing the source. This reproduces the selector outputs rather than importing the hidden sheet wholesale. All 620 cached values for the saved selector setting (2017) matched the resolved values. The source was also viewed in Excel.

The selected sheet contains 155 countries. Its hidden lookup table also contains TWN and TTO, which are not on the selected sheet and were therefore excluded. Source ranks, population, continent, thresholds and GDP are excluded. Country Grapher, Regions Graph, gender differences and continent summaries are alternative views or breakdowns outside the guide's selected scope. Data Sources and Lookups were used as metadata and selector evidence.

## Output

- 3,100 unique country/year rows, 155 countries for each year 2006–2025.
- Active data codes: HPI, LIF, LSAT and ECF. All four requested measures are included; Component is selected in levels.
- Added LSAT (Life satisfaction, 0–10, Gallup World Poll) and ECF (Ecological Footprint, gha, York University Ecological Footprint Initiative) in green across all framework fields.
- Retained LAD (Self-reported wellbeing) and NCF (Carbon Footprint) in red in the framework. Their stale values are not included in active data. Ecological Footprint is not treated as equivalent to Carbon Footprint.
- Preserved the source's full numeric precision; data cells display four decimal places for readability. Existing HPI/LIF descriptions and unrelated template metadata remain unchanged.
- Kosovo's source code XKX is not in the template's country lookup. Its 20 rows are retained in yellow and documented in Comments, following the template instructions; import handling may require review.

## Validation and limitations

Independently compared every one of the 12,400 output cells to the original source lookup data. Verified unique country/year keys, all years and selected countries, all four requested components, framework codes and parent hierarchy, red/green fills, Kosovo row highlighting, and unchanged input hashes. All checks passed. 74 unrelated workbook parts were preserved byte-for-byte.

There are 11,492 numeric values and 908 missing values: HPI 434, LIF 17, LSAT 382, ECF 75. Missing values remain `n/a`, including 16 country/year selector keys absent from the lookup table. No interpolation or backfilling was performed by the conversion; source-provided estimates are retained.

Compared 4,798 overlapping HPI/LIF cells with the old base; 4,756 differ. These are source revisions or changed source availability. The replacement components were not compared as if methodologically identical to the retired components. Some source life-expectancy values are unusually low (for example CAF 2009 is 14.665); they are preserved exactly rather than corrected without evidence.

The source Intro identifies a 2026 data file; observations run through 2025. The unrelated indice tab retains the base's 2024 metadata and URLs. Existing unused data scaled #REF! errors and the country-converter #N/A are preserved, as are unrelated source named-range issues. Exported data contains static numeric values or n/a, with no formula errors.

Reviewed rendered data, framework and levels. Numeric display was adjusted only in the four active data columns; underlying values remain unchanged. New descriptions are wrapped. Original framework text outside the changes retains the template's existing layout.

Reproduce with `convert-hpi.py` and `validate-hpi.py`; the converter refuses to replace an output unless explicitly called with `--replace-output`. Detailed mapping, cell provenance and validation results are saved alongside the workbook and under tests.
