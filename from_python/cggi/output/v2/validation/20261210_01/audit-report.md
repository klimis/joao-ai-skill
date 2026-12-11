# CGGI independent audit — output/v2

**Original verdict: critical coverage and release-label errors. Reviewed copy: supplied aggregate scores corrected and reconciled; base-indicator data remains unavailable.**

## Scope and evidence

The greatest numeric output version is v2. The original export.xlsx is assessed separately from export_newversion.xlsx. All input/source and input/base workbooks were inspected. The only local guide, input/user/guide.txt, is empty (0 bytes). The source contains one sheet, DataTable, with 133 country rows and eight score series; no ranks, breakdowns, raw indicators, units or historical editions are present. All 14 native template tabs, their instructions, metadata, hierarchy, lookups, annotations and formulas were inspected. Producer PASS/valid claims were assessed only after independent mapping.

Source: C:\Users\klimi\Desktop\JoaoAi\from_python\cggi\input\source\chandler_good_governance.xlsx

Base: C:\Users\klimi\Desktop\JoaoAi\from_python\cggi\input\base\data-hub_index_scoreboard_template_Chandler Good Government_Index2025.xlsx

## Complete observation comparison

| Measure | Original v2 | Reviewed copy |
| --- | ---: | ---: |
| Countries | 117 | 133 |
| Release labels | 2025 (incorrect) | 2026 (user confirmed) |
| Numeric scores | 936 | 1,064 |
| Existing numeric values matching source | 936 | 1,064 |
| Missing supplied numeric values | 128 | 0 |
| Mismatched / extra numeric values | 0 / 0 | 0 / 0 |
| Duplicate observations | 0 | 0 |
| Framework nodes | 43 | 43 |
| Base indicators without supplied observations | 35 | 35 |

Numeric comparison is exact after parsing source numeric strings as numbers. The 936 matched original values have wrong edition keys: matching their numeric content does not validate their 2025 labels. All 133 reviewed rows use 2026. There are 4,655 unavailable base-indicator country slots (133 × 35), separate from the 128 omitted supplied aggregate scores. No all-n/a indicator columns or fabricated values were added.

Missing countries restored: AZE, BHR, COD, GIN, GMB, IRN, LBR, LSO, MKD, OMN, QAT, RUS, TCD, TGO, TTO, UZB.

## Release decision and source limitations

The supplied source labels all 133 rows 2025. The official current data table is explicitly 2026; the Singapore profile gives 2026 and 0.884, matching supplied C2. The official FAQ explains 13 added countries in 2026 and revised historical data. The user explicitly instructed: “Use 2026, following the publisher evidence”. This audit corrects the edition labels and metadata while preserving the original input. It does not claim a complete independently downloaded comparison with every live publisher score.

CGGI is a composite index: one overall index, seven pillars and 35 base indicators. The overall and pillar scores use type=score, min=0, max=1. These were already correct in the original and need no duplicate scale prose or raw unit. All base indicators remain in the current official hierarchy. Their observations and individual units are absent from the supplied aggregate-only file. The publisher describes public underlying data sources and displays indicator scores, so absence from this workbook is not proof raw values are unpublished. The 2026 full report/technical annex access pages require form submission; no form was submitted or gated resource bypassed. A direct host download of the public table failed DNS resolution; no partial external numeric dataset was used. No fallback is claimed, and no normalised values are substituted without establishing eligibility. Indicator level remains unselected, as it has no imported data. These limitations prevent certification of complete required base-indicator coverage.

Affected base-indicator codes: LFS_1, LFS_2, LFS_3, LFS_4, LFS_5, RLP_1, RLP_2, RLP_3, RLP_4, SIN_1, SIN_2, SIN_3, SIN_4, FST_1, FST_2, FST_3, FST_4, AMP_1, AMP_2, AMP_3, AMP_4, GIR_1, GIR_2, GIR_3, GIR_4, HPR_1, HPR_2, HPR_3, HPR_4, HPR_5, HPR_6, HPR_7, HPR_8, HPR_9, HRP_10.

All 43 framework definitions remain required. Removed components: 0. New components: 0. No red rows or new green highlights are warranted. The legacy stable code HRP_10 continues to mean Price Stability under HPR; it was not renamed solely to regularise its prefix.

## Findings and disposition

### CGGI-001 — critical — fixed

Scope: data; 16 countries / 128 numeric values.

Classification: converter error.

Original / finding: ["AZE", "BHR", "COD", "GIN", "GMB", "IRN", "LBR", "LSO", "MKD", "OMN", "QAT", "RUS", "TCD", "TGO", "TTO", "UZB"].

Expected / action: All 133 supplied countries and 1,064 scores.

Evidence: Full independent source-cell comparison in value-comparison.json.

### CGGI-002 — critical — fixed

Scope: data!B3:B119; indice!D2; 936 original score keys.

Classification: source mislabelling propagated by converter.

Original / finding: "2025 labels applied to 2026 scores".

Expected / action: Use 2026 for all 133 reviewed rows and release metadata.

Evidence: Source says 2025, but 133-country scope and Singapore 0.884 match publisher 2026 profile; explicit user confirmation.

### CGGI-003 — error — unresolved source limitation

Scope: 35 base indicators / 4,655 country-indicator slots.

Classification: source availability.

Original / finding: "No indicator observations or raw units in the supplied aggregate-only source".

Expected / action: Retain all current indicator definitions and document unavailable raw values/units; do not infer non-publication or invent fallbacks.

Evidence: All source sheets inspected: only DataTable with eight aggregate scores. Current official framework retains all 35 indicators. Full raw/normalised dataset not supplied..

### CGGI-004 — error — fixed

Scope: indice!M2, framework!C2.

Classification: converter omission / inherited framework description.

Original / finding: "117 entities; framework description says 120".

Expected / action: 133 entities and current framework description. Preserve indice.description unchanged..

Evidence: 133 unique source countries; publisher 2026 coverage; explicit user rule protecting indice.description.

### CGGI-005 — warning — fixed

Scope: framework!F2:F44.

Classification: inherited base defect.

Original / finding: "Global order rather than sequential sibling order".

Expected / action: Sequential order inside each parent using current published hierarchy, retaining stable codes.

Evidence: Template F1 annotation and current official Design of the Index hierarchy.

### CGGI-006 — warning — fixed; detailed current metric/reference-year metadata remains unavailable

Scope: framework!O2:P44.

Classification: inherited stale metadata.

Original / finding: "2025-specific frontier prose and historical base-indicator reference years".

Expected / action: 2026 aggregate reference year; remove unsupported current-edition assertions and leave unestablished indicator reference years blank.

Evidence: Base metadata refer to previous edition; current technical annex is gated and not supplied.

### CGGI-007 — error — fixed

Scope: indice!H2 and O2.

Classification: inherited base defect.

Original / finding: "Stale/inaccessible 2025 report URL; website URL in email field".

Expected / action: Current 2026 report access link and published info@chandlergovernmentindex.com email, with matching native links.

Evidence: Official Resources page and FAQ contact email.

### CGGI-008 — warning — fixed

Scope: Comments body.

Classification: converter omission.

Original / finding: "No current audit notes".

Expected / action: Replace old body with current coverage, release decision, missing indicators, zero removals and useful corrections.

Evidence: Explicit current-run Comments requirement.

### CGGI-009 — warning — fixed

Scope: data scaled!C3:D3.

Classification: inherited base defect.

Original / finding: "Two formulas contain data!#REF!".

Expected / action: Clear obsolete broken examples without rescaling source values.

Evidence: Same broken examples in base; scaling tab says IT performs scaling.

### CGGI-010 — warning — fixed

Scope: countries!M2.

Classification: inherited base defect.

Original / finding: "VLOOKUP on empty L2".

Expected / action: Guard blank input; retain exact lookup for populated input.

Evidence: Native base helper formula; blank and Azerbaijan engine checks.

### CGGI-011 — warning — fixed

Scope: Native workbook package.

Classification: converter preservation error.

Original / finding: {"missing_parts": ["xl/drawings/drawing1.xml", "customXml/itemProps2.xml", "customXml/item3.xml", "customXml/itemProps3.xml", "xl/threadedComments/threadedComment1.xml", "xl/threadedComments/threadedComment2.xml", "xl/persons/person.xml", "customXml/item1.xml", "customXml/itemProps1.xml", "customXml/_rels/item1.xml.rels", "customXml/_rels/item2.xml.rels", "customXml/_rels/item3.xml.rels", "customXml/item2.xml"], "retained_plain_annotations": 40}.

Expected / action: Restore original template custom XML, native drawing, threaded comments and persons; preserve existing annotations.

Evidence: ZIP inventory of source/base/export; final native parts retained byte-for-byte.

### CGGI-012 — warning — reported; preserved outside data correction scope

Scope: categories!B22:B26 hyperlink targets.

Classification: inherited template support links.

Original / finding: "2024-2029 labels still target 2019-2024 policy pages".

Expected / action: Report inherited unrelated links; preserve category selections/content in this audit.

Evidence: Base and export contain identical mismatched-era category hyperlink targets.

### CGGI-013 — informational — verified

Scope: data; all 936 original numeric values.

Classification: completed check.

Original / finding: "No existing numeric mismatches".

Expected / action: Preserve source values without rounding or rescaling.

Evidence: Every typed source/export value independently compared; zero extra values or duplicate observations.

### CGGI-014 — informational — verified

Scope: framework; all 43 definitions.

Classification: methodology / framework scope.

Original / finding: "All 35 indicator definitions remain current".

Expected / action: No pruning or green new rows; no fallback flags because no indicator values are imported.

Evidence: Current publisher hierarchy independently confirms framework; absence of source observations does not prove a node unused.

### CGGI-015 — informational — documented

Scope: base/source nominal 2025 overlap.

Classification: different editions / source mislabelling.

Original / finding: "744 differing score cells under the original source year label".

Expected / action: These are not treated as 2025 numeric errors or silently merged; reviewed source is assigned 2026, with original base preserved.

Evidence: Full base-source-differences.json; explicit release correction eliminates same-release overlap.

### CGGI-016 — informational — preserved by explicit user instruction

Scope: indice!K2 (description).

Classification: protected metadata.

Original / finding: "Original text describes 120 governments".

Expected / action: Restore and preserve the original export description exactly. Current coverage remains 133 in indice!M2 and data; disclose the wording difference in Comments..

Evidence: User instruction: never update indice.description; saved value equals original export value.

## Verification and preservation

- Source, base, original export and guide hashes remain unchanged. Producer logs/reports are preserved.
- Fresh saved-file reopening reconciled every one of the 1,064 source score values, stable countries and approved 2026 keys. Zero missing, extra, duplicate or mismatched aggregate observations remain. Zero is numeric and distinct from missing.
- All 43 unique framework codes, parent chains, cycles, supported levels, sibling sequences, direction, eight score scales, missing-indicator notes, named-range endpoints and metadata counts were verified. No unused node is identified, and no stale removed code is possible.
- Every unrelated typed cell equals the native base. Data from older base editions were not copied into the current release. Native template annotations, drawings, threaded comments/persons and custom XML were preserved byte-for-byte. Other validations, styles and relationships remain in the native base package.
- ZIP integrity, XML parsing and internal relationship targets passed. Native hyperlink targets agree with authored display text/email. Calculation settings are Automatic except data tables, iterative calculation enabled, 100 iterations and 0.001 maximum change.
- Broken scaling examples were cleared; retained direct-link caches match the first reviewed data row. The country helper is tested separately in memory for blank and populated input. Changed ranges were rendered and visually reviewed. Worksheet schema order/error caches and formula checks are run separately.
- Native Microsoft Excel reopening and recalculation were not performed. Artifact rendering, typed-reader reopening, formula checks and ZIP checks do not prove native Excel application behaviour.

## Producer claim assessment

The producer warned of 16 unmapped entities but still labelled its reduced export valid. All omissions are legitimate countries resolvable through the base lookup and reviewed aliases. Its structural preservation claim did not detect lost custom XML, native drawing and threaded comments/persons. Its release-year claim relied only on the wrong source year column. Numeric values it did export are verified correct.

## Evidence files

- audit.json: original counts, hashes, release decision and reviewed verification.
- issues.json: complete machine-readable findings.
- mapping.json and value-comparison.json: independent header/country mappings and full source-cell comparisons.
- base-source-differences.json: all 744 nominal-label differences from the old base, not treated as like-for-like release revisions.
- verification.json: full saved-file reconciliation and preservation checks.
- engine-checks.json: in-memory blank/populated country lookup checks.

## Official references

- https://chandlergovernmentindex.com/data-table/ — live table explicitly identifies 2026.
- https://chandlergovernmentindex.com/countries/singapore/ — 2026 profile, score 0.884 and 0–1 indicator/pillar scale.
- https://chandlergovernmentindex.com/design-of-the-index/ — composite structure, current 35 indicators and published ordering.
- https://chandlergovernmentindex.com/faq/ — 133 countries, 2026 scope changes, historical revisions, public source criteria and contact email.
- https://chandlergovernmentindex.com/download-resource/?file=10256 — official 2026 report access page.
- https://chandlergovernmentindex.com/download-resource/?file=10259 — official 2026 technical-annex access page.
