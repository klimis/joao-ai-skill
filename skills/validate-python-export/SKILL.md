---
name: validate-python-export
description: Independently audit and correct composite-index and scoreboard Excel exports produced by the separate Python converter in JoaoAi. Use for prompts such as "validate bti from_python" or "validate INDEX_CODE from_python". Compare the highest numbered output version with its raw source files, predefined base template and local guides, verify score/raw-value selection, scales, units and fallback flags, report all issues in chat, and save a corrected _newversion.xlsx copy beside the original export.
---

# Validate Python exports

## Resolve the job

1. Read project-root `AGENTS.md` and `REUSABLE_TASK.md`. Apply the latter's inspection, semantic mapping and verification principles with this workflow's paths. Read [the audit checklist](references/audit-checklist.md) before auditing workbooks.
2. Resolve only `from_python/{index_code}`. Never fall back to `lab`, another index, `_template_` or the root `old` backup. Creating/maintaining this skill does not authorize auditing any real index.
3. Inventory the job with the bundled helper and an available Python runtime:

   ```powershell
   python .\skills\validate-python-export\scripts\resolve_job.py bti --project-root .
   ```

   The helper only lists paths/files. It does not evaluate workbook quality or create a corrected export.
4. Take raw inputs from `input/source/` and templates from `input/base/`. Account for all inputs, including multiple sources. Their directories define their roles; filenames need not contain `source` or `base`.
5. Select the greatest **integer** N among `output/vN/` directories: `v10` follows `v9`. Freeze and record this version for the run. Never choose by modification time, lexical order or previous audit filenames. If the newest version has no exports, report a blocker instead of falling back. Reject equal numeric versions such as `v2` and `v02`.
6. Inventory original `.xlsx` files directly inside this version, excluding `~$` locks and previous `_newversion` review copies. Audit every primary export, or an explicitly named subset in that same latest folder. Identify auxiliary workbooks and document exclusions. Establish source/base pairing from contents and supported provenance. Ask only if a material pairing ambiguity remains; never silently take the first filename.
7. Before mapping, read every applicable guide in full. Look in the index root, `input/`, `input/user/`, `input/source/` and `input/base/`, including nested support folders. Include guide, readme and instruction files and referenced documents. Apply explicit user instructions first, including the shared data selection methodology, then index guides, then template instructions, then generic defaults. Record guide paths and material rules. Distinguish processing instructions from producer logs and audit claims.

## Independently reconstruct the expected result

1. Inspect the base ReadMe, metadata, framework, selected levels, data sheet(s), breakdowns, country lookups, named ranges, validations and styles. Apply [Data selection methodology](../../REUSABLE_TASK.md#data-selection-methodology-convert-and-validate) to independently classify the framework and establish required series: composite overall/aggregate scores with explicit scales, base-indicator raw values with individual units, or scoreboard raw indicators with individual units and no aggregates. For composite base indicators only, permit published normalised values when raw values are not published, with evidence, an explicit scale and a visible indicator flag in the workbook and report. Older aggregate-only guide/template defaults do not override this methodology. Determine actual sheet names and header rows, including `data scores` or other legacy layouts. Do not assume one schema or reuse another index's extraction layout.
2. Inspect all source sheets/blocks, merged headings, formulas/caches, units, countries, years, scores versus ranks, hierarchy and missing markers. Account for the entire source, not a few visible rows. Import all releases required by the guide/user; distinguish release year from underlying measurement years.
3. Build a fresh source-to-template mapping or adapter with source-cell evidence. Independently derive country/component identities, parent relationships, selected levels, breakdown keys, observations and expected values. Check both source-to-export completeness and export-to-source provenance.
4. After establishing source facts, read producer files such as `transformation-plan.json`, `components-diff.json`, `inspection.json`, `validation.json`, `llm-audit.json` and logs when available. Treat them as claims to challenge. Never accept a PASS flag, matching row count or comparison against the producer's own intermediate file as proof. Do not rerun or modify the separate converter just to audit its existing output.
5. Compare every expected eligible observation and every exported value, including missing observations, against independent source extraction. Compare stable keys, not positions. Keep zero distinct from missing. Preserve precision and justify numerical tolerances from source precision/computation. Verify raw-versus-score selection, explicit scales/units, normalised-value fallback eligibility/flags, scaling and direction against the actual source and guide. Do not infer scales from observed ranges or mix normalised values into gaps in a raw series. Treat missing supplied data separately from confirmed non-publication; record unresolved metadata/availability as source limitations rather than inventing evidence.

### Kosovo identifiers

Recognize `XXK`, `XKK` and `XKX` (case-insensitive) as user-approved equivalent input identifiers for Kosovo. Accept all three without an invalid-country, unmapped-entity or non-ISO warning, or special highlighting solely because of that code. Normalize their country identity when comparing keys and detecting duplicates. **Always save Kosovo as uppercase `XKX`**, even when a source, base or original export uses `XXK` or `XKK`. Apply this canonical code consistently to saved data, applicable country lookups, cached identifiers and references; preserve the original input workbooks. Do not retain a base/export spelling that conflicts with `XKX`. If aliases produce duplicate observations, reconcile identical duplicates and report conflicting values instead of treating them as different countries. Apply explicit guide/user highlighting for other substantive reasons as usual.

## Diagnose and correct

1. Follow every applicable check in the checklist. Record each issue's severity, original export cells, source/base evidence, actual versus expected result, affected scope/count and correction. Separate converter errors from inherited base defects, legitimate source revisions and source limitations.
2. Correct every issue supported by evidence. Start from the export when safe, restoring lost template parts from the base. Rebuild from source/base when the export is fundamentally corrupt. Preserve unrelated work and native template features; use an authoring method that preserves their integrity.
3. Preserve absent base framework nodes and mark their full rows red. Add genuinely new nodes in green with unique codes, supported levels/parents and sibling order. Determine presence from source structure across the full import scope, not from whether values are blank. Retain structural umbrellas, supported stable codes and base descriptions unless a replacement is evidenced.
4. Do not fabricate unavailable scores, identities, units or methodology. Continue independent checks while resolving ambiguity. If a valid corrected workbook can be produced with unresolved items, deliver it and report them prominently. If a blocker prevents trustworthy correction, preserve the original, explain the blocker and never claim a validated workbook exists.

## Save and verify

1. For each original `{file}.xlsx`, write `{file}_newversion.xlsx` **in the same selected `output/vN/` folder**. Base this name on the exported file, not the input template. Do not create `vN+1`, overwrite the Python export, audit your previous correction as the original or create `_newversion_newversion` chains.
2. Always create the reviewed copy, even when no correction is needed. In that case, make a byte-for-byte copy and report the completed checks.
3. Keep run-specific adapters, mappings, evidence, complete issue lists, reports and temporary validation artifacts under `output/vN/validation/{run_id}/`. Hash all sources, bases and original exports before work and verify they remain unchanged. Preserve existing producer logs/reports.
4. Validate the candidate before replacing an older `{file}_newversion.xlsx`. If that canonical review already exists, preserve it in the run's `previous/` folder first, then replace only that review file. If Excel locks it, keep the prepared candidate and ask the user to close it. Never overwrite/delete the original to resolve a lock.
5. Reopen the **saved** workbook with a typed reader and compare every eligible observation again. Independently validate custom extraction against original source cells. Verify key uniqueness, full mapping, precision, missing markers, framework code/parent/order validity, cycles, highlights, data-level selection and breakdown references. Check metadata hyperlinks, named/validation ranges and unaffected content/features. Inspect changed ranges visually and verify relevant formulas/caches in a suitable engine when required. Report uncompleted checks.
6. Assess the **original Python export separately from the corrected workbook**. Include version, sources/base/guides, framework classification, countries/releases/components/breakdowns, value types and scales/units, each flagged fallback indicator, expected/exported/missing/extra observations and matched/mismatched values with checked counts. Give a clear verdict: pass, corrected or unresolved/blocked. Never treat untested checks as a pass or invent a quality percentage.
7. Report all issues/errors in chat with severity, affected scope, evidence and fixed/unresolved status. Group repetitive cell errors without concealing total counts or affected keys/ranges. Supply the complete machine-readable issue list and readable audit report in the run folder when evidence is long. Never show only the corrected state and hide the original tool failures. Link each reviewed workbook and audit report.

Use this output contract even if the Python tool's own naming, report format or validation rules differ.
