# Startup and scaleup index: first version

Created `STSCI_newversion.xlsx` in this directory using `../template.xlsx` only as the structural and formatting reference. The display name is **Startup and scaleup index**, as requested. The requested project code **STSCI** is used consistently across the index, framework and data headers. The source workbook and template remain unchanged.

No local processing guide or additional AGENTS.md was present in `lab/stsci` when the source was inspected.

## Imported content

The source is `ESS_data source.xlsx`, sheets `Info` and `Database`. Every source sheet was reviewed. `Database` has 9,270 records spanning 2020–2025. Its `Year` values already incorporate the publisher's reference-year alignment, so the supplied years are retained.

The template's index instructions request aggregate scores, with underlying indicators represented in the framework. The first version therefore contains:

| Item | Result |
| --- | --- |
| Data rows | 168 unique entity/year rows |
| Coverage | 27 EU countries plus the separate EU27 aggregate |
| Years | 2020–2025 |
| Aggregate series in `data` | 17 |
| Framework | 1 Index, 4 Pillars, 12 Components, 36 Indicators |
| Source/export scores independently checked | 2,856 |
| Numeric/missing scores | 2,856 / 0 |
| Genuine numeric zeros preserved | 6 |
| New framework components | 53, all highlighted green |
| Missing framework components | 0 |

`Database!G` (**Value**) supplies the original treated and rescaled scores on a **0–1 scale**, including the publisher's existing data treatment. No additional scores, imputation, aggregation, inversion or scaling were calculated. `H` and `I` are alternative EU-relative representations and are not mixed with `G`. Ranks, performance groups, flags, raw observations and numerator values are not imported as score components.

All 36 underlying indicators remain in the framework but their data values are excluded under the template's index-only rules. This excludes 6,414 underlying-indicator source rows, including raw-only observations for nine non-EU countries. No composite score series is supplied for those nine countries. The excluded records remain intact in the source workbook.

Country identifiers use the supplied template's ISO2/Eurostat-to-ISO3 lookup, including `EL → GRC`. The source's `EU27_2020` is preserved separately as `EU27`, with its six data rows highlighted yellow and explained on `Comments`.

The 2026 first publication edition is recorded in `indice`, separately from the 2020–2025 observation years. `indice` also records 36 indicators, 27 country entities, the official contact email, report and data-page URLs. Categories selected for the overall index are SDGs 8 and 9, EC prosperity and competitiveness, Economy and finance, and Research and Innovation. These are editorial content classifications.

## Hierarchy and source evidence

The hierarchy was checked against Table 1 of the **European Startup & Scaleup Scoreboard 2026, Methodological Report**, printed pages 13–14. The supplied aggregate labels identify all 17 score series. Deterministic codes encode the hierarchy; source indicator numbers 1–36 are preserved in `STSCI_I01` through `STSCI_I36`.

| Pillar | Component code and label | Underlying indicator numbers |
| --- | --- | --- |
| STSCI_1 Framework conditions | STSCI_1_1 Innovation-friendly regulation | 1–3 |
| STSCI_1 Framework conditions | STSCI_1_2 Best talent | 4–6 |
| STSCI_1 Framework conditions | STSCI_1_3 Access to infrastructure, networks and services | 7–9 |
| STSCI_2 Better finance | STSCI_2_1 VC investments | 10–13 |
| STSCI_2 Better finance | STSCI_2_2 Business R&D expenditure | 14 |
| STSCI_2 Better finance | STSCI_2_3 Public sector expenditure | 15–18 |
| STSCI_3 Fast market uptake and expansion | STSCI_3_1 Intellectual assets & commercialisation | 19–21 |
| STSCI_3 Fast market uptake and expansion | STSCI_3_2 Expansion | 22–23 |
| STSCI_3 Fast market uptake and expansion | STSCI_3_3 International competitiveness | 24–27 |
| STSCI_4 Impacts | STSCI_4_1 Startup & Scaleup ecosystem impacts | 28–32 |
| STSCI_4 Impacts | STSCI_4_2 Economic impacts | 33–35 |
| STSCI_4 Impacts | STSCI_4_3 Diversity | 36 |

Indicator 15 belongs to **Public sector expenditure**, not Business R&D expenditure. The full source-to-code mapping, parent relationships, sibling order and evidence are retained in `mapping.json`. `normalized.json` includes the source cell for each imported score.

Sources consulted:

- [Official methodology publication, DOI 10.2826/6763581](https://op.europa.eu/en/publication-detail/-/publication/09bdd86e-5e2a-11f1-aa6d-01aa75ed71a1/language-en).
- [Methodological report full text](https://outlook.stpi.niar.org.tw/pdfview/2c94808a9e679eca019e826b9fd84aa3), a mirror of the EU-authored publication. The official download could not be fetched in this execution environment. Its title, DOI and publication year were cross-checked against the official publication page.
- [Official report publication](https://op.europa.eu/en/publication-detail/-/publication/d51fff2b-5e29-11f1-aa6d-01aa75ed71a1/language-en).
- [Official scoreboard](https://projects.research-and-innovation.ec.europa.eu/en/statistics/performance-indicators/european-startup-scaleup-scoreboard).
- [EISMEA](https://eismea.ec.europa.eu/index_en). The report imprint identifies the contact as `EISMEA-EU-ECOSYSTEMS@ec.europa.eu`.

The source warns that post-cutoff JRC revisions to scaleup estimates are not reflected in the release. Published values were retained. No unverified copyright or audit URL was invented.

## Template treatment and verification

The template's example framework, sample GLP data, example breakdowns, and obsolete scaling formulas were cleared. They were demonstrations, not historical STSCI components, so they are not retained as red missing entries. `levels` now selects Index, Pillar and Component, with Indicator retained as an unselected fourth level.

Native lookup/help sheets, sheet order and visibility, validations, comments/drawings and relationships were preserved. The existing named ranges already cover 53 framework rows and four levels. Two unused filter names, unused external-link parts and the old calculation chain were removed; six scoped names were redirected from old external workbooks to the corresponding local lookup ranges. This prevents inherited broken template references from becoming part of the new index. The original unrelated `countries!M2` lookup helper still contains its cached `#N/A`; the actual output data does not use it.

Validation covers independent source-to-normalized completeness, every saved score, numeric sums, real zeros, entity/year uniqueness, source/template SHA256 hashes, framework code uniqueness, parent validity, cycles, sibling order, selected levels, highlighting, sample-data removal, native-feature preservation, internal relationship targets, calculation settings, scoped formula/errors and worksheet XML order. All 9 authored sheets were rendered and reviewed. 61 unrelated workbook parts were preserved byte-for-byte.

Computer Use was not performed because the last Computer tool request was rejected. The output was reopened with a typed spreadsheet reader and Artifact Tool, with rendering and ZIP/XML validation. No Excel UI verification is claimed.

## Reproduction

Use the bundled primary runtime. Run `prepare-stsci.py`, then `node build-stsci.mjs`. The root `preserve-template.py` packages only the nine authored sheets from `tests/authored.xlsx` into a copy of `../template.xlsx`. Run `tests/finalize-stsci.py`, `tests/validate-stsci.py` and `node tests/review-stsci.mjs` afterward. The supplied template remains untouched; all index-specific scripts and outputs are in this directory and test artifacts are in `tests`.

The completed validation report is `STSCI_newversion.report.json` beside the output. The shared mapped exporter is not used as the writer for this first version because its base-comparison logic would retain generic demonstration components as if they were historical STSCI entries.
