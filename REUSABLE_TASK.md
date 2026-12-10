# Update a composite-indicator workbook

This document describes the **`convert {index_code}`** task in `lab/`. For **`validate {index_code} from_python`**, read `skills/validate-python-export/SKILL.md` instead; it applies the inspection/mapping principles below to the Python input/output layout and saves a reviewed copy alongside the latest export. See `readme.md` for both prompt patterns.

Place each index's workbooks in `lab/{index-code}` and prompt Codex with **`convert idi`**, **`convert bti`**, or the relevant code. You can also name specific input files.

> Convert the files in lab/{index-code} using REUSABLE_TASK.md. Inspect the source structure afresh, build a mapping for this pair, and create `<base>_newversion.xlsx` in that directory. Ignore `old` and previous exports. Preserve missing framework components in red and add new ones in green. Complete the conversion and validation, and explain any material mapping assumptions.

The root contains only shared tools and instructions. Keep input/output workbooks, mappings, adapters, reports and index-specific helpers in the selected `lab/{index-code}` folder; place its test artifacts under `tests`. The existing root `old` folder remains an untouched backup.

## What is reusable

This is an **agent-assisted task**, not a promise that a fixed script can understand every unknown spreadsheet. The reusable part is the inspection, semantic mapping, export and verification process. Every new source must be inspected again. It might have different sheet names, headers, orientations, country identifiers, units, years, hierarchical codes, merged headers or multiple tables.

`export-indicator.ps1` handles an explicitly mapped wide table, long table, or a normalized intermediate file produced by a custom adapter. The examples in `lab/bti` apply to the original BTI pair only. **Never automatically reuse that mapping for another source.**

## Procedure for the next run

Before step 1, inspect the selected `lab/{index-code}` directory for a processing guide such as `guide.txt`, `guide.md`, or another clearly named guide text file, and read every applicable guide in full. Follow its index-specific sheet selection, metadata mapping, exclusions, breakdown definitions and output layout. Guide instructions override the generic defaults below, including which tabs to update and where data headers belong; explicit user instructions override the guide. Record the guide filename and material rules in the mapping/report. Resolve conflicting guide instructions from the available context, asking only if a material ambiguity remains. Adapt the exporter or use an index-specific adapter when necessary; do not silently ignore a guide because the shared exporter assumes a different layout.

For example, `lab/egovb/guide.txt` specifies the `Machine readable format` and `Metadata` sheets, excludes the `EGOV_LIFE_EVENTS_2023` breakdown, requires populating the output `breakdowns` tab from the source `breakdown` column, and places the generated breakdown `data id` in `data` row 2 above each indicator code. These are EGOVB-specific rules, not defaults for other indexes. Validate the generated breakdown IDs and their references in the data header as part of that conversion.

1. Resolve the requested index under `lab` and inspect only that directory's top-level Excel files. Honor explicitly named input files. Otherwise a filename containing `source` identifies the source; if no such filename exists, identify the base by its template sheets and the source by its dataset contents. Exclude Excel lock files (`~$...`) and previously generated `_newversion` files. Never inspect or modify `old` or another index's data. If multiple plausible pairs remain, ask which pair to use.
2. Read the new base's `ReadMe`, `framework` and `data` sheets. Inspect referenced `levels` and country-code lookup sheets as needed. Determine the actual field names, header rows, hierarchy and missing-value convention; classify the framework and select levels/value types using **Data selection methodology** below. Do not assume this base is the BTI template.
3. Inspect **all** source sheets, header blocks, merged regions, formulas/cached values and data boundaries. Determine where country, release year, component, value, unit, score/rank and hierarchy are represented. Preserve every release actually present, unless the user requests a subset. Do not infer coverage from a filename.
4. Build a fresh, reviewable mapping for this pair. Prefer published identifiers and documented hierarchy. Normalize whitespace/Unicode for matching. Do not conflate similarly named components, silently fuzzy-match countries, assume row order identifies countries, or infer methodological equivalence from names alone. For renamed components, retain the base code when the identity is supported and record the evidence. Retain base descriptions unless the source supplies a supported replacement. Ask only when an unresolved ambiguity affects the result.
5. Classify components using the union of the source sheets being imported. A blank or `n/a` value does not mean the component is absent. Add actual new components with unique codes, their supported levels, parents and sibling order, and green fill across all framework fields. Retain absent base components in red. Keep structural umbrella nodes; if they are not represented in the source, mark them red under the user's rule and explain that this is absence from the file, not proof of methodological removal. Exclude ranks and administrative columns from observations, and record those exclusions.
6. Map country labels to the base's supported identifiers. Resolve aliases using the lookup and document exceptions. Preserve full numeric precision and normalize missing values to the template convention. Never copy stale base values into missing source observations. Include the overall/aggregate scores and base-indicator raw values required by the methodology below, even when an older guide/template defaults to aggregate-only data; apply a narrower scope only when explicitly requested by the user.
7. For wide or long data, write a fresh JSON mapping using the schema below. For transposed tables, multirow headers, year columns, multiple blocks or another irregular structure, write a **source-specific extraction adapter** that produces the normalized records below with source-cell evidence. Inspect and validate that adapter's result before exporting. Do not pretend that choosing `wide` will handle those structures automatically.
8. Run the exporter with the fresh mapping. It is currently designed for the inspected data-hub template: framework headers in row 1 and data codes in row 2. If the new base differs, adapt the writer and its checks to that base first. Preserve unrelated sheets and workbook parts. If new component counts exceed template named ranges or validation ranges, extend the relevant framework references too; review any tables, conditional formatting or comments whose ranges depend on moved rows.
9. Verify country/year uniqueness, component mapping coverage, missing values, every exported value and its required scale/unit, normalised-value fallback flags, framework code uniqueness, parent validity, absence of hierarchy cycles, row highlighting, and preservation of unrelated sheets. Compare overlapping base/source releases to distinguish source revisions from conversion errors. For a custom normalized adapter, independently check source-to-normalized completeness and values; the writer's round-trip verification alone cannot prove that a custom adapter extracted the correct cells.
10. Save `<base stem>_newversion.xlsx` and its report. Do not overwrite either input. Report framework classification, releases/countries/value counts, scales/units, each flagged fallback indicator, additions, missing components and material assumptions. Leave the new workbook linked for the user.

## Data selection methodology (convert and validate)

Apply this methodology to both `convert {index_code}` and `validate {index_code} from_python`. Determine whether the framework is a composite index or a scoreboard from published methodology and source structure; record the classification and evidence. Do not classify it from the workbook filename alone. These rules supersede older guide/template defaults for data-level and value-type selection. Explicit user exceptions take precedence; continue to follow guide/template rules for layout and other matters.

| Framework | Methodological role | Values to collect | Required metadata |
| --- | --- | --- | --- |
| Composite index | Overall index and every component level above the last level, including pillars, dimensions and sub-dimensions where present | Published scores | Explicit scale for each score series, for example `0-100`, `0-1`, or `EU = 100` |
| Composite index | Last level: base indicators | Published raw values | Each indicator's own measurement unit, for example `% of total working hours`, `EUR per inhabitant`, or `number per million population` |
| Composite index | Base indicator whose raw values are not published | Published normalised values as a fallback | Explicit scale and an indicator flag explaining that raw values are not published |
| Scoreboard | Every indicator; no aggregation into components or an overall score | Published raw values | Each indicator's own measurement unit |

- Identify base indicators by their methodological role in the published hierarchy, including branches of different depths. Do not treat a pillar with missing children as a base indicator merely because the source omits those children. Do not fabricate aggregates for scoreboards.
- Inspect all applicable source/metadata sheets for raw values before using the composite-indicator fallback. Distinguish confirmed non-publication from values merely absent from supplied files. Record the evidence and affected indicator codes/releases/breakdowns; disclose an unresolved availability question instead of asserting that raw values are unpublished. Do not replace individual missing raw observations with normalised scores in the same raw series.
- State scales and units explicitly in the saved workbook using the template's appropriate metadata fields, linked unambiguously to each series. A label such as `score`, `normalised`, `%`, or `index` is insufficient when it does not specify the actual scale or measurement meaning. Preserve published scale/reference details; do not infer them from observed minima/maxima or silently rescale values. Keep raw measurement units distinct from score scales.
- Flag every fallback indicator visibly in its workbook metadata or a cell comment, using an existing flag/notes field where available, and in the conversion/audit report. State `Normalised values used; raw values not published`, its scale and affected scope. Preserve the import schema and existing green/red component-highlighting semantics; do not add arbitrary data columns to carry flags.
- Record each series' role, value type, scale or unit, source evidence and any fallback in the mapping/report. If metadata vary by release or breakdown, preserve those distinctions. If required raw values, scores, units or scales cannot be established, use the missing-value convention where applicable and report the limitation; never fabricate them. The normalised fallback above applies only to composite base indicators, not scoreboards.
- During conversion and independent validation, check completeness of required levels/indicators, raw-versus-score selection, every series' scale/unit and all fallback flags against source evidence. Treat incorrect value types, omitted eligible series, missing required metadata and unflagged fallbacks as issues. Report unresolved source limitations separately from conversion errors. Adapt the mapping, extractor or writer if needed to implement this methodology.

## Run the mapped exporter

No Python, Excel automation, downloaded packages or global configuration changes are required. Windows PowerShell uses the built-in ZIP/XML libraries.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\inspect-workbooks.ps1 -Directory .\lab\idi
powershell -NoProfile -ExecutionPolicy Bypass -File .\export-indicator.ps1 -Directory .\lab\idi -Mapping .\lab\idi\mapping.json
```

The execution-policy option applies only to this script process. Paths in a mapping are relative to the selected index directory. When `-Directory` is omitted, the exporter uses the mapping file's directory. The exporter refuses to overwrite an existing output. Use `-Output "C:\full\path\different-name.xlsx"` if retaining multiple exports; keep that file inside the selected index's folder.

### Wide or long mapping

```json
{
  "SourceFile": "new-source.xlsx",
  "BaseFile": "template.xlsx",
  "Sheets": [
    {
      "Name": "Results",
      "Layout": "wide",
      "HeaderRow": 3,
      "CountryColumn": "B",
      "YearColumn": "C",
      "LastRow": 140,
      "IgnoredColumns": ["A"],
      "IgnoredRows": []
    }
  ],
  "Components": [
    {
      "Source": "Published component label",
      "Code": "C1",
      "Name": "Component name",
      "Level": "Criterion",
      "Parent": "P1",
      "Order": 1,
      "Evidence": "Published identifier and hierarchy supporting this match"
    }
  ],
  "CountrySheet": "countries",
  "CountryNameColumn": "L",
  "CountryCodeColumn": "M",
  "CountryAliases": {"Reviewed country alias": "ABC"},
  "ExcludedHeaders": ["Rank"],
  "IgnoredSheets": ["Definitions"],
  "Notes": ["Definitions sheet reviewed; contains no observations."]
}
```

Column letters, row numbers and country-lookup columns above are examples, not defaults to apply blindly. For a constant release year, omit `YearColumn` and supply `Year`. For a long table, set `Layout` to `long` and add `ComponentColumn` and `ValueColumn`; `Source` then matches the component labels in rows. A new code also needs reviewed `Name`, `Level`, `Parent`, `Order` and optionally `Description`. Existing descriptions remain from the base. Non-score metadata for new components should be populated from evidence if required by the new template.

### Normalized records for any other layout

Set `Sheets` to `[]` and `NormalizedFile` to a local JSON file produced by the current source's adapter. Retain `Components`, country mappings and explanatory notes in the mapping. Each record uses framework codes as its value keys:

```json
[
  {
    "Country": "Afghanistan",
    "Year": "2026",
    "Values": {"C1": "4", "C2": "n/a"},
    "Evidence": "Source sheet Results: country B12, release C2, C1 H12, C2 J12"
  }
]
```

The exporter validates and writes these records, but the agent must validate their extraction against the original source. Keep the per-run adapter and mapping alongside the audit report for reproducibility.

`excel-utils.ps1` provides the shared workbook reader, and `inspect-workbooks.ps1` profiles the selected index's workbooks. Index-specific run notes, adapters and tests belong in its `lab` folder; see `lab/bti/README.md` for the completed example.
