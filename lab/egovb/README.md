# EGOVB conversion

The local `guide.txt` was applied to the current `Machine readable format` and `Metadata` sheets. The previous-version sheets were not imported. The source column named `brkdown` implements the guide's `breakdown` field.

The export includes 41,879 source records, pivoted into 206 entity/year rows and 602 component/breakdown columns. It covers 37 countries and the source aggregates EU and EUplus, across the years actually stored in the file (2020–2025). No unsupported year offset was applied despite the 2026 filename.

All 57 records for `EGOV_LIFE_EVENTS_2023` were excluded. The 12 remaining breakdowns are listed in `breakdowns`; their numeric IDs appear in `data` row 2, above framework codes in row 3. Data starts in row 4. Numeric precision is retained; displayed scores use two decimals. Source blanks and `.` become `n/a`, as do combinations not supplied by the source. No missing scores were calculated or copied from the old base.

The framework retains the 19 original components and adds 36 source-coded components in green. Distinct identifiers in the redesigned hierarchy remain distinct, even when labels resemble earlier measures. No original component is marked missing because all remain represented in the historical source data. New hierarchy levels are registered in `levels`. Standalone Digital Decade/DESI measures have no invented parent when Metadata supplies none. Labels and hierarchy for new components come from the current Metadata sheet; detailed descriptions were not fabricated.

EU and EUplus are regional aggregates, not ISO3 countries. Their source labels are retained, their data rows are yellow, and an explanation is included in `Comments`. Country codes use the base lookup, including EL → GRC. Code casing variants and EUPlus/EUplus are normalized. Metadata aliases E_GOV_bus/E_GOV_cit describe the source's e_gov_Bus/e_gov_Cit breakdowns.

Validation independently checked all 41,879 retained source records, all 57 exclusions, 124,012 output score/missing-value cells, header-to-breakdown references, framework parents and fills, and frozen headers. There are 1,856 differences among 2,014 comparable historical aggregate cells versus the older base; the export follows the supplied source rather than replacing those values with older observations. These comparisons do not establish methodological equivalence between versions.

Artifact Tool authored and rendered the changed sheets. Final packaging retained 58 unrelated OOXML parts byte-for-byte, including the untouched template tabs and native workbook features. Existing errors in the hidden `data scaled` and country-helper cells were preserved. Computer Use capture failed with `SetIsBorderRequired failed (0x80004002)`, so native Excel UI verification was unavailable.

## Reproduce this pair

Use the bundled Python and Node executables returned by `load_workspace_dependencies`. `node_modules` is a junction to the bundled package directory; it must point to the runtime on the current host.

1. Run `extract-egovb.py` to read the two source files.
2. Run `prepare-egovb.mjs` to produce the reviewed conversion plan and source audit.
3. Run the spreadsheet skill's artifact-operation marker, then `build-egovb.mjs` to author the changed sheets and render previews under `tests`.
4. Run `finalize-egovb.py` to preserve unrelated template parts and independently validate the saved workbook. It refuses to overwrite an existing export.
5. Run `inspect-artifact.mjs` with the final workbook filename as its argument for final-file render verification.

This adapter is specific to the inspected EGOVB files and guide. Inspect any replacement source and its guide afresh.
