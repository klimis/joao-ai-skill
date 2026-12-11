# DHL conversion

The pair-specific adapter follows `guide.txt`. It reads country labels in column A and score years across row 1. Six sheets contain score years 2001–2024 in B:Y and ranks in Z:AW; Information contains score years 2017–2024 in B:I and ranks in J:Q. Rank ordering is verified before exclusion.

The guide's `Breath` refers to the source's `Breadth`. Existing uppercase codes DHL, C1, C2, D1–D4 are retained. D5–D8 and I1–I35 remain in the framework in red because the source does not supply them. Existing hierarchy and descriptions are preserved. The data sheet retains the same seven component columns as the base.

All 180 countries and territories and 24 source years are retained, producing 4,320 rows. Missing scores are `n/a`. Full source precision is preserved with two-decimal display. Country aliases and cell-level provenance are recorded in conversion-plan.json and source-audit.json.

The source does not state its publication year. Existing indice metadata is preserved; Comments explains this distinction. Old and new scores at identical country/year keys are not necessarily comparable because the base used a release-year convention.

Run prepare-dhl.py with bundled Python, build-dhl.mjs with bundled Node, then the root preserve-template.py with --sheets framework,data,Comments and the base, tests/authored.xlsx, and final output paths. Run validate-dhl.py and build-dhl.mjs --final for checks. The local node_modules junction uses bundled dependencies. The packager refuses to overwrite exports. All other original workbook parts remain intact.

Inspect future sources afresh before reusing or adapting this mapping.
