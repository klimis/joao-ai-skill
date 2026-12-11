# IEF independent verification - 11 December 2026

Original verdict: **correction required**. The reviewed copy reconciles every supplied observation. Complete methodological data coverage remains unresolved because the source omits pillar scores and raw sub-factor observations.

## Scope and evidence

- Selected greatest numeric version: output/v1. One original export, export.xlsx. No alternate primary exports.
- One source: heritage-index-of-economic-freedom-2026-08-19_2017.xlsx. One predefined base: data-hub_index_scoreboard_template_Index of Economic Freedom2025.xlsx.
- input/user/guide.txt is empty. No additional processing guide found. Shared project data-selection and preservation rules apply.
- The base ReadMe and all fourteen sheets were examined, including lookups, levels, breakdowns, names, validations, formulas, links and native package features.
- Source contains one sheet, in!A1:O185. Country is column A, Index Year is B, and C:O contain overall/twelve component scores. No ranks, breakdown dimensions, raw blocks or extra releases are present. All 184 rows specify edition 2026. The filename suffix 2017 is not the edition.
- Fresh source reconstruction preceded reading producer plans/reports. Producer validation reported success_with_warnings and skipped eleven entities; its own PASS/valid claims were not used as audit proof.

## Original export comparison

| Check | Result |
| --- | ---: |
| Source countries | 184 |
| Exported countries | 173 |
| Expected source slots | 2392 |
| Source numeric scores | 2352 |
| Source missing markers | 40 |
| Existing matched slots | 2249 |
| Existing matched numeric scores | 2,209 |
| Mismatched values | 0 |
| Missing source scores | 143 |
| Extra keys | 0 |
| Duplicate keys | 0 |

The 143 missing slots are all numeric scores, thirteen for each omitted country. Every existing numeric value and all forty missing markers match the source. Comparisons use exact typed equality with no tolerance: values are imported directly, without computation, rounding, rescaling or imputation. All source zero values remain numeric zero.

| Omitted code | Exact source label |
| --- | --- |
| BHS | The Bahamas |
| CIV | CÃ´te d'Ivoire |
| COG | Republic of Congo |
| KGZ | Kyrgyz Republic |
| MKD | North Macedonia |
| MMR | Burma |
| PHL | The Philippines |
| STP | SÃ£o TomÃ© and PrÃ­ncipe |
| SWZ | Eswatini |
| TUR | TÃ¼rkiye |
| XKX | Kosovo |

## Methodology and framework

This is a composite index. The official publisher defines twelve 0-100 economic-freedom components grouped into four pillars, with the overall score derived from the twelve components. The twelve supplied freedom scores are aggregates above their underlying sub-factors, so they are retained as scores without raw-value fallback flags. All seventeen aggregate definitions have structured type/0/100 scales. Four pillar score columns remain n/a because the source supplies no pillar observations; no average is invented.

The 2026 method supports the sixty base framework nodes. It additionally identifies the raw government-expenditure input and a discretionary investment-policy deduction, now represented by GOV_GS_1 and OPE_IF_8. Both added definitions are green. There are no removed codes. All existing codes, parents and descriptions are preserved; sibling ordering is corrected. Forty-five sub-factor definitions now have missing-observation notes. Supported raw units were populated; 31 units/assessment codings remain unresolved. These codes are: RUL_PR_1, RUL_PR_2, RUL_PR_3, RUL_JE_1, RUL_JE_2, RUL_JE_3, RUL_GI_1, RUL_GI_2, RUL_GI_3, REG_BF_1, REG_BF_2, REG_BF_3, REG_LF_1, REG_LF_2, REG_LF_3, REG_LF_4, REG_LF_5, REG_LF_6, REG_LF_7, OPE_IF_1, OPE_IF_2, OPE_IF_3, OPE_IF_4, OPE_IF_5, OPE_IF_6, OPE_IF_7, OPE_FF_1, OPE_FF_2, OPE_FF_3, OPE_FF_4, OPE_FF_5.

No sub-factor observations are present in this source. Public availability has not been exhaustively established across the cited third-party providers. No claim that raw values are unpublished, no normalised fallback and no fabricated raw values are made. The Sub-factor data level remains unselected. Metadata number indicators is the publisher-defined twelve freedoms, separate from the count of framework leaves.

General reference dates are updated to the 2026 edition and its study window. Component-specific historical inputs mean that the general window is not a precise observation date for every underlying variable. indice.description is unchanged, including its over-broad normalisation wording.

## Findings and correction status

### IEF-01 - error - data!A3:O175: 11 entire country rows absent

Actual: 173 countries and 2,209 numeric scores. Expected: 184 countries and 2,352 numeric scores.

Evidence: Source in!A2:O185. Full keyed source-cell evidence and omitted keys are in source-evidence.json and original-comparison.json.

Action: Restored all eleven countries and 143 scores using reviewed aliases, including mojibake names. Kosovo uses XKX in data and lookup. Status: fixed.

### IEF-02 - error - indice!L2:M2

Actual: [43, 173]. Expected: [12, 184].

Evidence: Heritage defines twelve economic freedoms; source contains 184 unique countries. 43 counted only the original sub-factor rows.

Action: Corrected counts while retaining all framework definitions. Status: fixed.

### IEF-03 - warning - framework!F3:F61

Actual: Order increases globally from 2 through 60. Expected: Order 1..n within each parent.

Evidence: Current hierarchy and template parent/order rules.

Action: Reassigned sibling order without changing existing identities or parents. Status: fixed.

### IEF-04 - warning - framework!P2; P7:P18

Actual: 2025 and Q3 2023 - Q2 2024. Expected: 2026 edition and general Q3 2024 - Q2 2025 study window, with historical-input exceptions.

Evidence: Official 2026 methodology/About period-of-study section.

Action: Updated reference metadata; source release years remain 2026. Status: fixed.

### IEF-05 - error - framework: missing government-expenditure input and additional investment-policy penalty

Actual: 60 framework nodes, 43 sub-factor definitions. Expected: 62 framework nodes, 45 sub-factor definitions after adding two evidenced inputs.

Evidence: 2026 methodology Government Spending and Investment Freedom sections. These are base omissions, not new methodological changes in 2026.

Action: Added GOV_GS_1 and OPE_IF_8 in green with units and source links. Existing sixty nodes retained; no removals. Status: fixed.

### IEF-06 - warning - RUL/GOV/REG/OPE; framework!Q3:T6; levels!C3

Actual: Four structural pillars have no data or scale metadata. Expected: Disclose unsupported pillar scores rather than calculate averages.

Evidence: The complete source has only overall and twelve component scores; it has no pillar columns.

Action: Kept four pillars, stored score/0/100 metadata, exposed four n/a columns and documented the gap. No pillar score computed. Status: values unresolved; representation corrected.

### IEF-07 - warning - All 45 sub-factor definitions; 31 unresolved units/assessment codings

Actual: No raw sub-factor values in source; some raw units unestablished. Expected: Published raw values with individual units; normalised fallback only when its eligibility is established.

Evidence: Every source sheet/cell inspected. Source has thirteen aggregate score columns. Publisher methodology refers to original raw and qualitative inputs, many from external providers. Absence from this file does not establish non-publication.

Action: Retained sub-factor definitions and marked their missing observations. Added supported units. Sub-factor data level remains unselected. No fallback claimed. Status: unresolved source coverage.

### IEF-08 - warning - indice!K2

Actual: Description says every component is min-max normalised. Expected: Publisher uses multiple scoring rules.

Evidence: 2026 methodology includes quadratic and assessment/deduction scoring.

Action: Preserved indice.description exactly as instructed; disclosed the wording issue in current Comments. Status: documented; description deliberately unchanged.

### IEF-09 - warning - Template drawing/custom XML and formula caches

Actual: Export lost xl/drawings/drawing1.xml, customXml parts and saved caches for its seven formulas. Expected: Native template features preserved; valid formulas have usable caches.

Evidence: Direct ZIP part comparison against base; independent formula/cached-value reads. Equivalent comment parts were rewritten, not all lost.

Action: Packaged authored corrections in original native template; preserved annotations, drawing and custom XML bytes. Recalculated retained formulas. Status: fixed; native Excel reopening untested.

### IEF-10 - warning - data scaled!C3:D3; countries!M2

Actual: Two formulas contain #ref!; blank lookup input gives #N/A in base. Expected: No broken unused examples; blank lookup input remains blank.

Evidence: Original/base formula text and base cached errors.

Action: Cleared unused scaling examples A3:D3. Country lookup is blank-aware and includes Kosovo at row 247. Status: fixed.

### IEF-11 - warning - Named ranges indicators/levels; Comments body

Actual: Ranges extend to 495/108; no current review entries. Expected: Current dependency ranges and concise current notes.

Evidence: Defined names and complete Comments inspection.

Action: Reconciled ranges to framework A2:A63 and levels A2:A5. Replaced the review body with current findings/coverage notes. Status: fixed.

### IEF-12 - informational - Source country labels including CIV, STP and TUR

Actual: Mojibake and country aliases. Expected: Stable country identities.

Evidence: Exact source strings retained in source-evidence.json; reviewed aliases in plan.json.

Action: Mapped explicit aliases only. Original source unchanged; no fuzzy matching or score transformation. Status: resolved.

## Saved-workbook verification

The saved copy contains 184 country/year rows for 2026 and 2,352 source numeric scores. All 2,392 source slots are freshly checked against original source cells, alongside 736 explicitly unavailable pillar slots. The complete aggregate grid has 3,128 slots and 776 n/a markers. Full checks cover key uniqueness, typed precision/zeros/missing values, framework identities, parents/cycles/order, new highlights, no unsupported removals, current Comments, scale/unit metadata, level selection, dependency ranges, Kosovo lookup/code, metadata hyperlinks, unchanged protected description, unrelated typed content, ZIP/XML and internal relationships. Input/base/original export hashes remain unchanged. Candidate checks run before canonical review replacement. Original export remains untouched.

Native annotations, drawings and custom XML are preserved from the base. Three retained formulas have caches checked after recalculation; obsolete broken examples were cleared. Formula/schema check results are recorded in final-checks.json. Visual changes are rendered and inspected. Excel calculation settings are Automatic except data tables, iterative calculation enabled (100 iterations, 0.001). Native Excel reopening was not performed.

During authoring, copying a country-row format exposed an Artifact Tool parent-format error. It was resolved by assigning the added row values and matching font directly. This did not alter the original files.

## Audit files

- source-evidence.json: every source key, value and exact cell.
- original-comparison.json: full missing keys and original value comparison.
- issues.json: complete machine-readable findings.
- verification.json: corrected-workbook checks and remaining source limitations.
- inputs.json: frozen original/input hashes.
- plan.json: reviewed country aliases, hierarchy, units and authoring changes.

## Official references

- https://economicfreedom.heritage.org/pages/about - composite classification, twelve freedoms, four pillars, study window and scoring framework.
- https://static.heritage.org/index/pdf/2026/2026_indexofeconomicfreedom_methodology.pdf - current hierarchy, original sub-variables and scoring methods (especially Government Spending and Investment Freedom).
- https://economicfreedom.heritage.org/pages/all-country-scores - published source column structure.
