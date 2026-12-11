# HPI validation — 11 December 2026

Result: the original export's observations are correct. A separate reviewed copy fixes metadata, framework references and review notes. Source limitations and unrelated template errors remain documented.

## Files and scope

- Source: `Happy-Planet-Index-2006-2025-public-data-set.xlsx`.
- Base: `data-hub_index_scoreboard_template_Happy Planet Index 2024 .xlsx`.
- Audited export: `data-hub_index_scoreboard_template_Happy Planet Index 2024 _newversion.xlsx`.
- Reviewed output: `HPI_validated_20261211.xlsx`. The original already occupies the base's `_newversion` filename, so a separate filename preserves that original export.
- Guide: `guide.txt`, read in full. Select `1. All countries`; map G→LIF, H→LSAT, I→ECF, J→HPI; use every C5 year option. The explicit guide requests new LSAT/ECF definitions replacing LAD/NCF.

All three input workbooks remain unchanged, verified by SHA-256. `indice.description` is preserved exactly from the original export, including in the saved copy.

## Independent data checks

The audit reads the original source independently. It verifies all 775 selected-sheet country/key/component formulas and the C5 validation against `Lookups!A2:A21`, then resolves the selected view by country/year against `All Data`. All 620 cached values for the saved year, 2017, agree with that extraction. No producer mapping or producer PASS result is used as extraction evidence.

| Check | Result |
| --- | ---: |
| Country/year rows | 3,100 |
| Countries in the selected panel | 155 |
| Observation years | 2006–2025, all 20 years |
| Data cells checked | 12,400 |
| Numeric observations | 11,492 |
| Missing observations (`n/a`) | 908 |
| Value mismatches | 0 |
| Duplicate country/year keys or conflicting Kosovo aliases | 0 |
| Missing or unexpected exported country/year keys | 0 |
| HPI values for 2025 | 134 |

| Series | Numeric | Missing | Role and metadata |
| --- | ---: | ---: | --- |
| HPI | 2,666 | 434 | Overall composite score. `type=score`, `min=0`, benchmark `base_value=100`; no published hard upper cap established. |
| LIF | 3,083 | 17 | Base indicator: life expectancy at birth, both sexes, years. |
| LSAT | 2,718 | 382 | Base indicator: published mean Ladder of Life response. Native bounded survey measure, `type=score`, `min=0`, `max=10`, unit supplied. |
| ECF | 3,025 | 75 | Base indicator: Ecological Footprint, global hectares per person. |

This is a composite index. The three base measures are supplied in their native units; no normalised-value fallback is needed. Calculation intermediates in `All Data` are not additional framework components.

## Issues corrected in the reviewed copy

1. **Obsolete components:** removed LAD (Self-reported wellbeing) and NCF (Carbon Footprint), previously retained as red framework rows. Kept HPI and LIF and the guide's new LSAT/ECF definitions. LSAT/ECF remain green relative to the base. Sibling order is now 1, 2, 3.
2. **Stale category references:** changed `categories!E2:F2` from LAD/NCF to LSAT/ECF, retaining the existing topic assignments. Updated the `indicators` named range and parent-selection validation to the supported framework.
3. **Incomplete measurement units:** supplied LSAT's native response unit and clarified ECF's per-person denominator. These values have not been transformed.
4. **Wrong life-expectancy source label:** changed UNDP to UN Population Division, resolving the source metadata/header disagreement using the original `All Data` header and 2026 methodology.
5. **Stale release metadata:** changed latest release from 2024 to 2026, refreshed report/data links and their existing native hyperlink targets, and changed the latest HPI entity count from 152 to 134. The all-years panel still contains 155 countries, including countries with component observations but missing HPI scores.
6. **Unsupported HPI hard maximum:** the 2026 formula calibrates 100 to a target country. It permits values above 100, so treating 100 as a hard maximum is unsupported. This is an inference from the published formula. Stored 100 as `base_value`, left `max` empty, retained the published minimum of zero, and added a current explanation. No observations were rescaled.
7. **Kosovo warning and highlighting:** removed yellow fills applied solely because XKX was absent from the older template lookup. XKX is approved by the current project instructions. No country identity or observation changed.
8. **Stale Comments:** replaced the previous review body with ten current notes covering removals, coverage, metadata, units, estimates and unresolved source/template issues. Preserved the Comments title and instructions.

## Source limitations and pre-existing errors

- **Two suspect life-expectancy values:** Central African Republic (CAF), 2009 = 14.665 years and 2022 = 18.818 years, at `All Data!G3:G4`. Both are preserved exactly and flagged for source-owner review.
- **Missing observations:** all 908 `n/a` values reflect source blanks or 16 country/year keys absent from the selected lookup. No stale base values, interpolation or normalised substitution were introduced. The absent keys are listed in `tests/audit-20261211.json`.
- **Scope exclusions:** TTO and TWN each have 20 backend rows but are absent from the guide's selected country view. They are excluded as instructed. Gender and region views, ranks, population, GDP, thresholds and predictors are outside this guide's scope.
- **Source estimates:** published interpolation of life-satisfaction gaps and regression estimates of Ecological Footprint remain in the native series. The supplied data do not identify every estimated observation individually.
- **Old helper errors:** hidden `data scaled!C3:D3` contains existing `#REF!` formulas/caches, and `countries!M2` contains an existing `#N/A` lookup result. These unrelated cells and their workbook parts are preserved byte-for-byte; none feeds the static delivered `data` values.
- **Broken source names:** 11 source defined names contain `#REF!`, including one obsolete external-workbook reference. They do not affect the verified `years` selector or selected extraction; the raw source is preserved.
- **Historical comparability:** 4,549 of 4,800 overlapping HPI/LIF base-versus-source cells differ under exact comparison. These differences are between the older base and the supplied new edition; they are not export mismatches. Do not mix the editions or backfill new-source gaps from the base.

## Verification and preservation

The saved copy is reopened with a typed reader and every data value is rechecked against independent source evidence. Tests cover types, precision, country/year uniqueness, hierarchy, parent validity, sibling order, removal of obsolete codes and references, green fills, units/scale metadata, native link targets, current Comments, input hashes and exact preservation of `indice.description`.

The edits are authored with Artifact Tool. A targeted OOXML transfer retains the original package's unrelated parts, validation extensions, formula caches, native annotations and styles instead of replacing them through a broad workbook round trip. Eight package parts change; all other parts remain byte-identical. Calculation settings are Automatic except data tables, with iteration enabled at 100 iterations and 0.001 maximum change. Modified views are rendered and visually reviewed. No live Excel recalculation is needed to validate the unchanged static observations, and no claim is made that the unrelated helper errors were repaired.

Detailed evidence, reproducible audit scripts, final checks and visual inspection artifacts are under `tests/`, with this run identified by `20261211`.

## Published metadata consulted

- [2026 publication page](https://hotorcool.org/publications/the-2026-happy-planet-index-report/) — edition, latest coverage and report/data destinations.
- [2026 methodology](https://hotorcool.org/wp-content/uploads/2026/07/HPI-Methodology-paper.pdf) — component definitions, UN Population Division source, Ecological Footprint denominator and score benchmark.
- [HPI FAQ](https://happyplanetindex.org/frequently-asked-questions/) — component continuity and limits on comparison between editions.
