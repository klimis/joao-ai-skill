# CDI validation — 11 December 2026

Updated existing export: `data-hub_Commitment to Development_index_2023_newversion.xlsx`. Original export backed up under `tests/validation_20261211/original-export.xlsx`. Base and all eight XLSM files unchanged.

## Result

All 1,938 exported values agree with independent source evidence: 1,900 scores in the eight XLSM files, plus 38 overall scores in the live official CGD table. The 1,900 source normalisations were also independently recomputed from their ranking input columns. All 304 component scores agree with the live table at its published whole-percent display precision.

## Corrections and findings

- Explicit user scope: every column F score block in each 2025 sheet. I1-I42 retain published normalised scores, rather than raw values. Raw inputs exist in the supplied workbooks. This is a user exception, not a raw-data-unavailable fallback.
- Source fractions in column F are expressed as percentage points (x100). All 51 data series use framework type=score, min=0, max=100 and higher-is-better direction. Available source precision is retained.
- Overall scores: https://www.cgdev.org/cdi#/ . Verified live on 11 December 2026 with release 2025, Country Group All and Income-Adjusted Rankings OFF. Integer precision is retained. All 304 component percentages agree at displayed precision.
- Removed 1 unused framework component: SC7, Migrants and Refugees. The 2025 source separates Migrants (SC24) and Refugees (SC25). SC7 has no current observations or children. SC24/SC25 remain the only new definitions relative to the base and stay green.
- Source order corrected for C2 groupings SC4/SC5/SC3 and for indicators I6/I4/I5 and I13/I12. Existing identifiers and supported parent links are retained. Spelling corrected in names I27 and I42.
- Parent dropdowns now use the complete retained framework, including SC24 and SC25. Obsolete overlapping parent validation ranges were replaced and the indicators named range was reconciled.
- Themes and subcomponents are structural groupings. CGD methodology page 20 states that subcomponents are not a unit of measurement. No separate scores are published for these grouping nodes in the supplied files. SC1/SC2 are retained structural parents of I1/I2.
- indice.description differs from the base because the earlier conversion rewrote it. Its original export wording is preserved exactly during this validation, as required.
- Only the 2025 score release is supplied. Underlying historical raw-data years are not additional CDI releases. Israel and Russia are excluded from CDI 2025 by the publisher. No old base observations were carried forward.
- Unrelated inherited defects remain in data scaled!C3 and D3: two formulas contain #REF! references. This auxiliary sheet is preserved and is not the validated data scores sheet.
- Across all 108 source sheets, 406 cached error cells occur outside the imported ranking score/input cells (debug cells, preliminary calculations and supporting datasets). All selected F scores and normalisation inputs are numeric and independently verified. Source error addresses are listed in the external audit evidence.
- No index-specific processing guide was present. Current project methodology applies with the explicit column F score exception. Sources include Development Finance sheet named " 2025" (leading space).

## Evidence and scope

No producer mapping, normalised intermediate or cached overall JSON was used to establish expected values. Fresh source inspection covers every sheet in each XLSM. The independent block mapping and all 1,900 cell comparisons are in `tests/validation_20261211/final-audit.json`. The live published ranking, read directly from the website on 11 December 2026, is in `live-ranking.txt` in the same folder.

The supplied source ranking sheets have one score release, 2025. Supporting raw observations include earlier measurement years, which are not relabelled as additional CDI releases. Ranks, income-adjusted alternatives, comparison tables and raw source inputs are excluded by the explicit column F instruction.

The 42 indicator series are an explicit user exception to the default raw-value methodology. Every affected framework row I1–I42 carries a Footnotes flag. Raw inputs are published in the supplied files, so no indicator is falsely marked “raw values not published”.

Sources: https://www.cgdev.org/cdi#/ (2025, All, income adjustment OFF); https://www.cgdev.org/sites/default/files/cdi-2025-methodology.pdf (printed pp. 20–22, structural groupings and normalisation); https://www.cgdev.org/publication/commitment-development-index-2025 (country exclusions).

## Saved-workbook verification

38 unique country/year observations; 51 unique score columns; 78 retained framework rows; 42 indicators; valid parents and unique sibling order; no hierarchy cycles; SC7 absent; SC24/SC25 fully green and no other green definitions; 0–100 score metadata verified; exact description preserved; fresh Comments only; source/base hashes unchanged; 79 unrelated ZIP parts byte-identical to the original export.

The data, levels, categories, countries and auxiliary sheets are unchanged. Two inherited #REF! formulas in data scaled C3/D3 remain as disclosed. Native Excel recalculation was not exercised; all validated observations are stored numeric values.
