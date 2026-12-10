# Composite-indicator conversion workspace

## Task routing

- **`convert {index_code}`** uses `lab/{index_code}` and `REUSABLE_TASK.md`, following the conversion rules below.
- **`validate {index_code} from_python`** uses the project skill **validate-python-export** at `skills/validate-python-export/SKILL.md`. Read that file in full and follow it. Its paths and output naming override the `lab` defaults for this task.
- For Python validation, raw sources are in `from_python/{index_code}/input/source/`, base templates in `input/base/`, and guides may be in `input/user/`. Read every applicable guide before mapping.
- Select the greatest numeric `vN` under `from_python/{index_code}/output/`, audit the original `.xlsx` exports there, report all issues/errors in chat, and save corrected copies as `{export_stem}_newversion.xlsx` in that same version folder. Exclude lock files and prior review copies. Preserve all inputs and original exports.
- Keep Python audit evidence, reports, adapters and test artifacts under the selected version's `validation/{run_id}/` folder. Assess the original export independently against source/base/guide evidence, not just the producer's own checks.
- Creating/maintaining skills or documentation does not authorize starting conversions or validations.
- For both tasks, apply **Data selection methodology** in `REUSABLE_TASK.md`: composite indices require scores with explicit scales for the overall index and every level above base indicators, and raw values with individual units for base indicators; scoreboards require raw indicator values with individual units and no invented aggregates. For composite base indicators only, use published normalised values when raw values are not published, state their scale, and flag each affected indicator in the workbook and report. This methodology supersedes older guide/template defaults for data-level and value-type selection unless the user explicitly requests an exception.
- For both tasks, recognize Kosovo input codes `XXK`, `XKK` and `XKX` case-insensitively as equivalent approved identifiers. **Always save Kosovo as `XKX`**, including applicable lookup/cache/reference fields, regardless of the source/base spelling. Preserve raw inputs; do not warn or highlight solely for an accepted input alias. Detect duplicate/conflicting observations across aliases.

## Conversion rules (`lab` workflow)

- Requests such as **"convert idi"** mean: inspect and convert the workbooks in `lab/idi`, following `REUSABLE_TASK.md`. Resolve the named index directory inside `lab`; never process a different index by default.
- Each source can have a completely different structure. Inspect the selected source and base afresh, then create a per-pair mapping or extraction adapter. Never reuse the BTI layout by assumption.
- Before inspecting or mapping the workbooks, look for local processing guides in the selected index directory (for example `guide.txt`, `guide.md`, or another clearly named guide text file) and read them in full. Apply their index-specific rules for sheet selection, metadata, exclusions, breakdowns, header rows and output structure. These rules take precedence over generic workflow defaults; explicit user instructions take precedence over the guide. Record the guide used and its material processing rules in the conversion report. If the existing exporter cannot implement the guide, adapt it or use a per-index adapter before exporting.
- Honor explicitly named input files. Otherwise inspect the selected directory's top-level Excel files, excluding lock files and `_newversion` outputs. A filename containing `source` identifies the source when available. If no filename has that marker, identify the base by its template sheets (`ReadMe`, `framework`, `data`) and the source by its dataset contents. Ask only if multiple plausible pairs remain.
- Keep shared code and general instructions at the project root, with shared skill resources under `skills/`. For conversion, store each index's input/output workbooks, mappings, adapters, reports, inspection scripts and fixtures under `lab/{index-code}`. Put conversion test artifacts in that index's `tests` directory. Python validation uses the version-local audit location above.
- Ignore the root `old` backup directory. Do not inspect it, move it, or write to it.
- Preserve input workbooks. Generate `<base stem>_newversion.xlsx` in the selected index directory. Preserve missing framework components in red; highlight genuinely new components in green.
- Read the template's instructions for layout and metadata fields; apply the shared data selection methodology to determine which levels and value types belong in `data`. Validate the extraction, scales/units, fallback flags and generated workbook before reporting completion.
- Shared commands from the root:
  - Inspect: `powershell -NoProfile -ExecutionPolicy Bypass -File .\inspect-workbooks.ps1 -Directory .\lab\idi`
  - Export after fresh mapping: `powershell -NoProfile -ExecutionPolicy Bypass -File .\export-indicator.ps1 -Directory .\lab\idi -Mapping .\lab\idi\mapping.json`
- An instruction to tidy the project does not authorize starting conversions for newly discovered datasets.
