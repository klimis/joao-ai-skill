# JoaoAi composite-indicator workbooks

This project supports two tasks: converting raw indicator datasets into our predefined Excel template, and independently validating exports made by the separate Python conversion tool.

Both tasks preserve `indice.description` unchanged. Report outdated or inconsistent wording in `Comments` and the report; never rewrite this field as part of metadata cleanup.

## Choose the task

| Task | Prompt | Inputs | Result |
| --- | --- | --- | --- |
| Convert raw data in this workspace | `convert {index_code}` | Source and base workbooks in `lab/{index_code}/` | `lab/{index_code}/{base_stem}_newversion.xlsx`, mapping and conversion report |
| Validate and correct a Python export | `validate {index_code} from_python` | Raw sources in `from_python/{index_code}/input/source/`, templates in `input/base/`, and original exports in the highest numbered `output/vN/` | Issues/errors reported in chat and `output/vN/{export_stem}_newversion.xlsx`, with an independent audit report |

Replace `{index_code}` with the actual directory name, such as `bti`, `idi` or `cdi`. These are agent prompts, not terminal commands. The named index and task determine the directory; the two workflows do not substitute for each other.

## Task 1: convert raw source workbooks

Place the source dataset(s) and base template in `lab/{index_code}/`. Include an index-specific guide when available.

Example prompt:

> convert idi

For detailed requirements:

> Convert cdi. Use the named base workbook and the component workbooks in lab/cdi. Import the requested score sheets, preserve the base hierarchy where supported, and explain any mapping assumptions.

The conversion follows `REUSABLE_TASK.md`. It inspects each new dataset and template afresh, reads applicable local guides before mapping, and creates a reviewed mapping or source-specific extraction adapter. It preserves inputs, adds genuinely new framework nodes in green, removes unused components, and replaces old `Comments` entries with useful current-run notes including removals and their reasons. It validates every exported value and the resulting structure.

Unless filenames are specified explicitly, a filename containing `source` helps identify the raw dataset. Otherwise, workbook contents identify source and base roles. Previous `_newversion` exports and Excel lock files are excluded from input selection.

Shared terminal helpers, when applicable:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\inspect-workbooks.ps1 -Directory .\lab\idi
powershell -NoProfile -ExecutionPolicy Bypass -File .\export-indicator.ps1 -Directory .\lab\idi -Mapping .\lab\idi\mapping.json
```

An irregular dataset or different template may require an adapter or writer changes before using the exporter. Never assume another index's layout.

## Task 2: validate an export from the Python tool

Use this directory layout:

| Location | Purpose |
| --- | --- |
| `from_python/{index_code}/input/source/` | Original raw datasets, possibly several workbooks |
| `from_python/{index_code}/input/base/` | Predefined base template(s) |
| `from_python/{index_code}/input/user/` | Optional processing guides, such as `guide.txt` |
| `from_python/{index_code}/output/v1/`, `v2/`, ... | Versions produced by the separate Python converter |
| `from_python/{index_code}/output/vN/validation/{run_id}/` | Independent audit evidence, reports, mappings and test artifacts |

Example prompt:

> validate bti from_python

To identify a particular export when the latest version contains several:

> validate bti from_python. Check bti-2026.xlsx in the latest output version against all source files and the base template.

The project skill `validate-python-export` selects the **highest numeric version**: `v10` is later than `v9`. It checks original `.xlsx` exports in that directory and excludes lock files and previous review copies. It does not silently fall back to an older version when the newest one is empty.

The audit independently reconstructs the expected result from source files, base instructions and local guides. It compares all eligible observations and exported values, country/year/breakdown keys, component mapping, selected score levels, hierarchy, metadata, highlights and template features. The Python tool's own plans, logs and PASS flags provide context; they do not prove correctness.

All issues/errors are reported in chat with affected scope and fixed/unresolved status. A complete audit report and detailed evidence are retained for the run. The report distinguishes problems in the **original Python export** from the outcome of the **corrected copy**, including checks that could not be completed.

For `output/v3/results.xlsx`, the reviewed workbook is **`output/v3/results_newversion.xlsx`**. The filename comes from the export, not the base template. A reviewed copy is created even when no correction is needed. Required framework cleanup and `Comments` refresh count as corrections. Sources, bases, original exports and the Python tool's reports/logs stay unchanged. A previous review is backed up under the audit run before its canonical `_newversion` file is replaced.

Creating or updating this skill does not start validation of any dataset. Request a specific index when ready. An unresolved source ambiguity is reported instead of being filled with invented values.

## Shared working rules

- Explicit user requirements take precedence over index guides, followed by template instructions and generic defaults.
- Apply [Data selection methodology](REUSABLE_TASK.md#data-selection-methodology-convert-and-validate) to both commands: composite overall/aggregate scores require explicit scales; base indicators require raw values and individual units. When composite base-indicator raw values are not published, use published normalised values with their scale and flag each indicator in the workbook and report. Scoreboards require raw indicator values with individual units and no aggregates. This methodology overrides older guide/template selection defaults unless the user explicitly requests an exception.
- Store score scales in `framework.type`, `min` and `max`; these fields satisfy the explicit-scale requirement without duplicate description/unit text. Store raw measurement units in the unit field, normally `explorer_unit`. Do not invent bounds for benchmark-based scales such as `EU = 100`; preserve their reference value and explain it in current `Comments`.
- Apply [Framework pruning and Comments](REUSABLE_TASK.md#framework-pruning-and-comments-convert-and-validate) to both commands: remove unused framework components instead of retaining red rows, preserve required structural ancestors, and keep new components green. Clear old `Comments` entries and write useful current-run notes, including removed codes/names and reasons. Update affected references after pruning.
- Read applicable guides in full before inspecting/mapping workbooks, including guides in `input/user/` for the Python workflow.
- Preserve source/base workbooks and original Python exports. Verify corrections against source evidence rather than the converter's own intermediate data alone.
- Kosovo input identifiers `XXK`, `XKK` and `XKX` are accepted aliases for the same country. Always save Kosovo as `XKX` in exported data and applicable lookups/references. Input alias spelling alone is not a validation error or a reason for special highlighting.
- Keep shared code and instructions at the project root and shared skill resources under `skills/`. Keep index-specific data, adapters and audit artifacts within the selected index.
- Ignore the root `old` backup directory. A project tidy-up or workflow setup request does not authorize processing other indexes.
