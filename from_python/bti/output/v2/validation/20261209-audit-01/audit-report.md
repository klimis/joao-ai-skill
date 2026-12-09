# BTI v2 independent validation

**Original export: corrections required.** All 5,764 exported scores match the source, but 12 country/year rows (264 scores) are missing.

**Reviewed copy:** 137 countries, 2024 and 2026 releases, 274 rows and 22 aggregate score series: 6,028 verified numeric scores.

## Sources and rules

- Source: `input/source/BTI_2006-2026_Scores.xlsx`; both supplied sheets, BTI 2026 and BTI 2024.
- Base: `input/base/data-hub_BTI_Transformation_index_2024.xlsx`.
- Guide: `input/user/guide.txt`: use both 2026 and 2024; ignore ranking columns.
- Base-selected levels: Sub-Index, Pillar and Criterion. The 52 underlying indicator fields remain in the framework; their raw values are excluded from data.
- Root project AGENTS.md, REUSABLE_TASK.md and validate-python-export audit instructions were applied. Latest numeric version was frozen as v2.
- Explicit user override: recognize Kosovo input identifiers XXK, XKK and XKX as equivalent and always save XKX, including the country lookup. Original input files retain their original identifiers.
- All producer input/output hashes match the supplied artifacts. Its warnings identify the six unmapped countries, but its valid/preserved conclusions do not establish completeness or native-feature preservation.

## All findings

### BTI-001: Six countries omitted in both releases

Severity: **error**. Origin: converter. Status: **fixed**.

**Locations:** data.

12 missing country/year rows and 264 missing scores. Resolve aliases; recognize Kosovo input codes XXK, XKK and XKX, and save Kosovo as XKX by user instruction.

| Country | Code | Release | Source row |
| --- | --- | --- | --- |
| Congo, DR | COD | 2024 | BTI 2024!28 |
| Congo, DR | COD | 2026 | BTI 2026!28 |
| Congo, Rep. | COG | 2024 | BTI 2024!29 |
| Congo, Rep. | COG | 2026 | BTI 2026!29 |
| Czechia | CZE | 2024 | BTI 2024!34 |
| Czechia | CZE | 2026 | BTI 2026!34 |
| North Macedonia | MKD | 2024 | BTI 2024!92 |
| North Macedonia | MKD | 2026 | BTI 2026!92 |
| Eswatini | SWZ | 2024 | BTI 2024!43 |
| Eswatini | SWZ | 2026 | BTI 2026!43 |
| Kosovo | XKX | 2024 | BTI 2024!63 |
| Kosovo | XKX | 2026 | BTI 2026!63 |

### BTI-002: Entity count changed to incomplete coverage

Severity: **error**. Origin: converter. Status: **fixed**.

**Locations:** indice!M2.

Actual 131; expected 137 countries, as present in both source sheets and the base metadata.

### BTI-003: Sub-index level names do not exactly match the levels vocabulary

Severity: **error**. Origin: inherited base. Status: **fixed**.

**Locations:** framework!D3:D4.

Actual Sub-index; the selected level in levels!A3 is Sub-Index. Align the two node labels with the template vocabulary.

### BTI-004: Level of Difficulty is under Governance Performance

Severity: **error**. Origin: inherited base. Status: **fixed**.

**Locations:** framework!E20, framework!F7, framework!F21:F24.

C13 belongs to Governance Index (SI2), separately from Governance Performance (P3). Reparent C13 to SI2 and update sibling ordering. Official methodology describes performance weighted by difficulty.

### BTI-005: Level of Difficulty has the wrong direction

Severity: **error**. Origin: inherited base. Status: **fixed**.

**Locations:** framework!K20.

Actual +1 (higher is better); difficulty represents greater constraints, so use -1. Source scores remain unchanged.

### BTI-006: Five indicator names retain older terminology

Severity: **warning**. Origin: inherited base. Status: **fixed**.

**Locations:** framework!B44, framework!B45, framework!B48, framework!B49, framework!B72.

Use the current source labels on the same supported question identities; preserve stable codes and existing descriptions.

| Code | Original name | Reviewed name |
| --- | --- | --- |
| I20 | Market-based competition | Market organization |
| I21 | Anti-monopoly policy | Competition policy |
| I24 | Anti-inflation / forex policy | Monetary stability |
| I25 | Macrostability | Fiscal stability |
| I48 | Civil society participation | Public consultation |

### BTI-007: Two governance descriptions are stale or misleading

Severity: **warning**. Origin: inherited base. Status: **fixed**.

**Locations:** framework!C20, framework!C7.

C13 refers to BTI 2018; P3 describes difficulty adjustment rather than unadjusted governance performance. Replace with release-neutral descriptions supported by the current methodology. All 274 source P3 values equal the mean of C14-C17, excluding C13.

### BTI-008: Formula cached results were discarded

Severity: **warning**. Origin: converter. Status: **fixed**.

**Locations:** countries!M2:M131, data scaled!C2:D3, data scaled!A3:B3.

The original base contains cached results for 136 formula cells. The export retains formulas but has no cached results, so data-only readers see blanks. Restore the native base parts for unaffected supporting sheets; inherited broken scaling formulas remain reported separately.

### BTI-009: A native template drawing and custom XML metadata were lost

Severity: **warning**. Origin: converter. Status: **fixed**.

**Locations:** xl/drawings/drawing1.xml, customXml/.

Restore native template parts/relationships from the base. Changed ZIP part names for comments/shared strings are not themselves errors; verify actual objects and annotations separately.

### BTI-010: Legacy scaling formulas contain broken references

Severity: **warning**. Origin: inherited base. Status: **unresolved (legacy auxiliary sheet; not used by imported data)**.

**Locations:** data scaled!C3:D3.

These formulas reference the nonexistent data scores sheet and #ref! ranges. They are outside the imported data table; preserve them unchanged and flag them, rather than fabricating a scaling model.

### BTI-011: Recognize all Kosovo aliases and always save XKX

Severity: **informational**. Origin: explicit user instruction. Status: **applied (not an input error)**.

**Locations:** data (XKX, 2024 and 2026), countries!M63, Comments.

The user approved XXK, XKK and XKX as equivalent input identifiers and requires XKX in saved exports. Both restored data rows and the output country lookup use XKX without an identifier warning or special highlighting; input files retain their original codes.

### BTI-012: Entity type does not match the template list

Severity: **error**. Origin: inherited base. Status: **fixed**.

**Locations:** indice!F2.

Actual Countries; the Entities dropdown permits Country. Use the supported exact template value Country.

### BTI-013: Primary contact email has trailing whitespace

Severity: **warning**. Origin: inherited base. Status: **fixed**.

**Locations:** indice!O2.

Trim the two trailing spaces; preserve the contact address itself.

### BTI-014: Six scoped named ranges reference old external workbooks

Severity: **warning**. Origin: inherited base. Status: **fixed**.

**Locations:** workbook definedNames.

Retarget the six scoped Entities/levels/Periodicity/Type definitions to their existing local lookup ranges, preserving their names and sheet scopes.

### BTI-015: Long decimal scores and one wrapped description are visually clipped

Severity: **warning**. Origin: inherited base. Status: **fixed**.

**Locations:** data!C3:X264, framework!C48.

Display scores to two decimals while preserving full stored numeric precision. Fit framework row 48 to its existing wrapped description; retain the text and column widths.

## Verification and limits

All 6,028 scores were checked again against original source cells using an independent column-address extraction. All 274 Governance Performance values also match the mean of the four corresponding performance criteria. No original values were rounded in storage; two-decimal formatting only affects display.

Checked uniqueness, complete country/year coverage, source precision, selected levels, all framework nodes, parents/cycles/sibling order, approved Kosovo identity, metadata, local named ranges, native drawing/custom XML, hyperlinks, annotations, validations and unchanged source/base/original hashes. 55 unaffected native parts match the base byte for byte.

The 130 country formula caches are restored from the unchanged template lookup. Four valid auxiliary links are refreshed for the new data. Two pre-existing data scaled formulas still have broken references and retain their original error caches; the primary data table has no formulas or error values.

The original countries and their values were not inferred from the producer plan. No source/base/original export was overwritten.

Native Excel repair/open behavior and the actual COIN importer were not exercised. Kosovo is always saved as XKX. XXK, XKK and XKX remain accepted input aliases under the user instruction.

## Methodological evidence

- [Official BTI methodology](https://bti-project.org/en/methodology), especially Analytical framework and Index aggregation.
- [BTI 2026 codebook](https://bti-project.org/fileadmin/api/content/en/downloads/codebooks/BTI2026_Codebook.pdf), pages 39–40 for difficulty, constraints and their direction.
- Source headers Q7.1, Q7.2, Q8.1, Q8.2 and Q16.4 support the five label updates.
- Base `countries!L28:M29`, `L34:M34`, `L43:M43`, `L63:M63`, `L92:M92` and the base XXK data row support the six restored identities.

Detailed evidence: `issues.json`, `missing-observations.csv`, `missing-observations.json`, `correction-plan.json`, `verification.json` and `input-hashes.json`.
