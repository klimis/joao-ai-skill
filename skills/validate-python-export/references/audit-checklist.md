# Export audit checklist

Use actual source/base/guide evidence. Mark checks not applicable with reasons and keep unverified checks visible.

## Scope and reproducibility

- Confirm the requested index, source/base files and greatest numeric output version. Record the choice before editing.
- Account for every original output workbook; distinguish primary exports from support workbooks using evidence.
- Read index guides, especially `input/user/guide.txt`, and template instructions. Record their rules and explicit user overrides.
- Inventory every source sheet and release, including exclusions with reasons. Distinguish release year from underlying measurement years.
- Hash inputs and original exports. Preserve them and producer reports. Keep audit artifacts in the selected version's run folder.

## Source mapping and completeness

- Establish component identities, hierarchy, country aliases, years, units, score/rank fields and breakdown dimensions independently of the converter.
- Normalize only insignificant whitespace/Unicode. Do not silently fuzzy-match similarly named components or countries.
- Trace exported observations to source cells. Verify every eligible source observation is represented and every exported observation is sourced.
- Compare the union of stable country/year/component/breakdown keys. Detect missing/extra keys, duplicates, conflicting duplicates, unintended cross-products and omitted years/countries.
- Compare all numbers, dates, text and missing values as actual types. Detect numbers stored as text, shifted columns, country-row misalignment, repeated values, precision loss, rounding, changed signs, wrong scaling, swapped scores/ranks and stale base values.
- Distinguish real zero from blanks, `n/a`, suppressed and not-applicable values. Apply the template's missing convention without erasing meaningful source distinctions.
- Verify aggregates, normalization and direction only when required by source/guide. Never synthesize unavailable aggregates from incomplete components without methodological authority.
- Compare overlapping base/source releases to distinguish actual source revisions from errors. Do not use stale base scores as current truth.

## Framework and data layout

- Check exact required sheet names, header rows/labels/order, component codes, entity/year fields and import schema.
- Apply **Data selection methodology** in root `REUSABLE_TASK.md` to both conversion and validation. Independently establish composite-index versus scoreboard classification from published evidence. Older guide/template level defaults cannot exclude required base indicators; record any explicit user exception.
- For composite indices, require the overall score and scores for every level above base indicators, with scales stored in `framework.type`, `min` and `max` (for example `score`, `0`, `100`). These structured fields are sufficient; do not require repeated scale prose in descriptions or `explorer_unit`. Preserve published bounds, including numeric zero. For benchmark scales such as `EU = 100` without fixed bounds, follow the shared reference-value/Comments rule and do not invent min/max. Require raw values and individual measurement units for base indicators; determine their role from the methodology even when branches have different depths.
- For composite base indicators whose raw values are not published, check the evidence of non-publication, published normalised values, scales in `type`/`min`/`max` and visible flags in framework notes/current `Comments` and the report, including affected codes/releases/breakdowns. Do not equate absence from supplied files with confirmed non-publication or mix normalised scores into missing raw observations. Report unresolved availability separately.
- For scoreboards, require raw values with each indicator's own measurement unit. Do not invent component/overall aggregates or apply the composite-only normalised fallback.
- Verify each series' structured scale fields or raw unit field, including release/breakdown differences. Keep score bounds separate from raw `explorer_unit` metadata. Do not infer scales from observed ranges, label normalised scores as raw units, silently rescale, or hide fallback flags only in external reports. Record missing required metadata, wrong value types, missing required series and unflagged fallbacks as issues without fabricating replacements.
- Require framework codes to be unique/nonempty. Resolve every data code to the right node and every level to the template vocabulary.
- Validate parents exist, hierarchy has no cycles, nodes sit at correct levels and sibling order represents source structure without accidental duplicates.
- Detect silent renames, conflated nodes, lost required ancestors, wrong parents, gaps caused by hierarchy changes and duplicate aliases.
- Remove unused components from `framework` instead of retaining/restoring red rows. Keep current source nodes and structural ancestors required by retained nodes. Judge usage across the full source/release scope; blank or all-`n/a` values alone are insufficient evidence of non-use. Do not flag correct pruning as missing-framework errors merely because the base had additional nodes. Add genuinely new source nodes in green across full rows, and do not mark unchanged nodes new.
- Verify that deleted codes leave no stale data headers, category references, parent links, counts, named/validation ranges or other dependent references. Reconcile the removed-code list and reasons with the actual base/output diff.
- Retain supported descriptions/codes. Populate new required metadata from evidence and flag missing required fields instead of inventing text.
- Check all-`n/a` columns against guide/user requirements. Remove them when required, not just because an otherwise required component has no observations. Never silently omit a component.

## Breakdowns and coverage

- Verify allowed/excluded breakdowns, dimension/group labels, IDs and uniqueness against source/guide.
- Verify data header breakdown IDs resolve to the breakdown table and match their associated component/country/year.
- Include every required breakdown; prevent totals, sexes, age bands and other dimensions from being merged or duplicated.
- Verify country identifiers against the base lookup, including aggregate regions, territories and non-ISO entities. Document approved exceptions and required highlighting.
- Recognize Kosovo input codes `XXK`, `XKK` and `XKX` as equivalent, case-insensitively, and **always save `XKX`** in data and applicable lookup/cache/reference fields. Preserve raw inputs; do not retain an alternative spelling in saved identifiers. Do not flag or specially highlight Kosovo solely for an accepted input alias. Detect duplicate/conflicting observations across aliases.
- Preserve required releases/entities. Do not carry obsolete base entities forward unless explicitly required and sourced.

## Metadata and template preservation

- Never update `indice.description`. Preserve its exact value from the original export during validation (or the base during conversion), even when outdated or rebuilding the workbook. Report discrepancies in current `Comments` and the report; verify the saved field is unchanged.

- Check index code/name, release dates, periodicity, entity type/count, indicator counts, developer identity, URLs, description, methodology and required licensing fields against evidence.
- Count indicators by methodological role; do not confuse framework-node or exported-series counts with underlying indicator counts.
- Clear old `Comments` entries and replace them with useful current-run notes, including removed component codes/names, counts and reasons, material corrections, fallback flags and unresolved limitations. Preserve structural headers/styles. Verify that no stale review entries remain and notes match the saved workbook. Keep exhaustive evidence outside the workbook.
- Preserve unrelated developer/category/lookup/instruction content and intended styles, formulas, native cell annotations, hyperlinks, charts, relationships, external links, validations and named ranges, while applying required dependency cleanup after pruning and the explicit `Comments` refresh above.
- Check that updated URL display text and hyperlink targets agree. Extend framework/data named ranges, dropdown references, tables and conditional formatting when rows/columns grow.
- Check stale formula ranges, shifted references, broken external links, accidental replacement by caches and unexpected Excel errors. Distinguish inherited errors from converter errors and report scope/impact.
- Preserve actual number/date/text types. Prevent helper sheets/columns from violating the import schema.
- Check saved XLSX ZIP/XML integrity and reopen it. Treat Excel repair requests as failures until resolved.
- Visually inspect changed regions for clipped labels, `####`, unreadable wrapping, missing highlights and data outside active ranges. Verify relevant panes/filters without redesigning unrelated sheets.

## Original verdict and final verification

- Capture original actual versus expected evidence for each finding before correction.
- Use critical for failures invalidating/preventing import/use, error for incorrect/missing results or required structure, warning for risks/limitations and informational for supported changes/context.
- Keep matched, mismatched, missing, extra and duplicate counts separate. Define a denominator if asked for an accuracy percentage; do not present partial coverage as complete accuracy.
- Explain every correction and unresolved issue. Record justified numerical tolerances and excluded checks.
- Reconcile the corrected output independently across the full scope, not just changed cells.
- Verify source/base/original export hashes again. Save the canonical reviewed copy in the chosen latest version and retain any prior review safely.
- State separate verdicts for the original and reviewed copy. Report all issue categories/scopes in chat, with complete issue/evidence files when needed.
