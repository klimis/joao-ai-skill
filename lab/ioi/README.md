# IOI conversion

Converted the supplied 2025 edition into the supplied 2024 Explorer template. The user selected `ioi_eur` for the overall IOI score and instructed that **timepoint**, rather than parenthesized actual year, determines observation years.

The output is `data-hub_index_scoreboard_template_Innovation Output Indicator_2024_newversion.xlsx`. Both input workbooks remain unchanged. The output retains the base filename as required, while `indice!D2` identifies edition **2025**.

## Processing rules

`guide.txt` was present and empty when inspected. There were no additional local guide rules. The explicit `levels` selections and the base's populated indicator columns include Index, Topic and Indicator, so all six raw indicator series were retained.

| Source table | Framework code | Years exported | Actual year at timepoint 2024 |
| --- | --- | --- | --- |
| `ioi_eur`, first full table, rows 4–49 | IOI | 2014–2024 | Not separately specified |
| `tra_pop`, rows 4–49 | TRA_POP | 2014–2024 | 2023 |
| `p_pct_pop`, rows 4–50 | PCT_POP | 2014–2024 | 2022 |
| `kiabi`, rows 4–49 | iKIABI | 2014–2024 | 2024 |
| `good_va`, rows 4–49 | GOOD_VA | 2014–2024 | 2022 |
| `serv_va`, rows 4–49 | SERV_VA | 2014–2024 | 2022 |
| `ent`, rows 4–49 | iENT | 2014–2024 | 2022 |

The first four digits of each row-3 header provide the year. Actual years remain documented in `prepared.json` and source-cell evidence. Numbers retain their underlying precision; `NA` becomes the required `n/a` text.

The main `ioi_int` table was excluded following the user's selection. The later European block contains 308 repeated cells matching the main `ioi_eur` table. The later international block contains 209 cells matching `ioi_eur`, of which 208 conflict with its own main table. Both source charts refer to these later subsets. Neither subset is imported a second time.

The four Topic components `IP`, `KIABI`, `ENT` and `TECH_CAP` have no score series in this source. Their existing hierarchy, descriptions and codes are retained, with red fill across all 24 framework fields and `n/a` scores. Raw `kiabi` and `ent` are mapped to `iKIABI` and `iENT`, preserving the distinction between raw percentages and normalized Topic scores. There are no new framework components.

Country identifiers use the base `countries` lookup, including Eurostat aliases `EL → GRC` and `UK → GBR`. `EU27_2020` retains the existing base aggregate code `EU27`. `EU27 average` is a distinct source aggregate supplied only on `p_pct_pop`. Both aggregate series are retained separately, highlighted yellow, and explained on `Comments`. Montenegro has no observations in the selected tables and its stale base records are omitted.

`indice` is updated to release edition 2025 and 45 country entities, excluding the two aggregates. Supplied framework components have latest timepoint 2024 in `year_reference`; absent Topic metadata is retained. Existing report and data URLs remain because the source supplies no replacement links or completed DOI. Those URLs require editorial review.

## Validation results

- 517 unique entity/year rows: 45 countries and two separate aggregate rows over 11 timepoints.
- 3,553 selected source cells independently reconciled against the normalized extraction.
- 5,687 exported data cells checked against the source, including 3,443 numbers and 2,244 `n/a` values.
- Numeric sums reconciled for each of the seven supplied series.
- Framework uniqueness, parent validity, cycles, level selection, highlighting, year selection and input SHA256 hashes passed.
- 58 unrelated workbook parts preserved byte-for-byte; existing native validations, relationships, annotations, external links and sheet order retained.
- Scoped formula/error scans, worksheet XML order checks and saved-file reopening passed. Changed sheets were rendered for visual review.
- 3,220 overlapping base/source observations compared. Of these, 2,670 differ beyond the comparison tolerance. They are documented as source revisions or source-series differences in the JSON report; source values govern the export.

The original hidden `data scaled` cells C3/D3 contain cached `#NAME?` errors, and the original country helper M2 contains `#N/A`. These unrelated template parts were preserved. No error was found in the authored data, framework, indice or Comments areas. The example `breakdowns` sheet is also preserved; the source supplies no breakdown dimensions.

Computer Use could not start because its managed runtime reported `Managed execution requires a usable CODEX_CLI_PATH`. Native Excel UI verification was therefore unavailable. Data, ZIP/XML, typed-reader and Artifact Tool rendering checks were completed. The bundled calculation-settings helper also encountered a Windows `os.fchmod` incompatibility; `tests/finalize-calculation.py` applies the equivalent workbook-only settings without changing application preferences.

## Reproduction and audit files

`prepare-ioi.py --series ioi_eur` creates the mapping, normalized records with cell evidence, and typed authoring matrices. `tests/build-ioi.mjs` authors the affected sheets with Artifact Tool. The root `preserve-template.py` packages only `framework,data,indice,Comments` into a copy of the original base. `tests/finalize-calculation.py`, `tests/validate-ioi.py` and `tests/review-output.mjs` apply and verify final settings and contents. These scripts use the bundled primary runtime.

The complete machine-readable report is stored beside the output with suffix `.report.json`. Inspection evidence and reviewed mapping remain in this directory; test workbooks, checks and previews are under `tests`. The output is never written over either input.
