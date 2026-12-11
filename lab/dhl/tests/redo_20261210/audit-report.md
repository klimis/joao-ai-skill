# DHL redo audit — 10 December 2026

Rebuilt the existing lab conversion from the original source/base and guide. User decisions: retain current methodological components despite unavailable data, and use separate combined-pillar codes while preserving D1–D8 meanings. The previous workbook, report, plan and helpers are backed up in this run’s previous folder.

## Verified result

- 180 countries/territories, observation years 2001–2024 and 4,320 country/year rows.
- 25,677 supplied numeric scores independently reconciled, without rounding or rescaling stored values.
- Fifteen aggregate definitions: seven supplied score series plus eight unavailable split-pillar series. The saved aggregate grid has 64,800 slots, including 39,123 n/a cells. Of these, 34,560 are the eight wholly unavailable split series.
- Current framework has 56 nodes: fifteen aggregates and 41 directional country-level indicators across thirteen flow families. The 14th flow type, international patenting, is global-trend only and was not invented as a country indicator.
- Nineteen definitions added in green: P1–P4 and I36–I50. Nine obsolete definitions removed. No current component is red merely because it lacks observations.
- indice.description preserved exactly. Native template annotations, drawings and custom XML preserved.

## Source and guide treatment

All seven Excel sheets were inspected afresh. Country names in column A are mapped through the base lookup and 22 reviewed aliases. B:Y are score years 2001–2024 except Information B:I for 2017–2024; repeated year blocks are ranks and were verified as ranks before exclusion. There are no additional raw indicator blocks. The guide’s Breath means Breadth. It maps combined pillar sheets to depth-only codes D1–D4; the user explicitly approved correcting that conflict using P1–P4. The resulting hierarchy retains D1–D4 under Depth and D5–D8 under Breadth. Combined pillars attach to DHL as a parallel aggregate view, not as children of Depth. No aggregate was recomputed.

The publisher’s 2026 report page links the supplied 2001–2024 dataset and identifies its edition, current authors and citation. Thus indice.latest release is 2026 while data.year preserves observation years. The researcher README explicitly identifies the XLS/CSV measures as country scores, separate from global depth percentages. All aggregate score scales are 0–100 in type/min/max. The external researcher CSV was reviewed for metadata but not imported; its displayed depth/breadth fields appear in another presentation form, so they were not used to invent missing split scores.

## Current methodological framework

The 2026 report’s Table 8.1 enumerates thirteen country-level flow families and which enter Breadth; Table 8.4 describes their depth/breadth weights. Published country profiles distinguish outward/inward values and their units. The framework therefore retains 25 depth directional measures and 16 breadth directional measures. These are framework definitions, not imported observations. Raw units are stated for depth variables; breadth distribution measures carry their structured score scales. Raw observations are not supplied, no eligible fallback observations exist in the source, and raw public availability is not fully established. This redo cannot certify complete methodological data coverage.

| Removed code | Obsolete definition | Reason |
| --- | --- | --- |
| I10 | Internet Bandwidth | Not in the current country-level flow structure |
| I11 | Telephone Call Minutes | Not in the current country-level flow structure |
| I13 | Printed Publications Exports | Not in the current country-level flow structure |
| I14 | Printed Publications Imports | Not in the current country-level flow structure |
| I25 | FDI Outflows | Not in the current country-level flow structure |
| I26 | FDI Inflows | Not in the current country-level flow structure |
| I28 | Telephone Call Minutes | Not in the current country-level flow structure |
| I30 | Printed Publications Exports | Not in the current country-level flow structure |
| I31 | Printed Publications Imports | Not in the current country-level flow structure |

## Issues and actions

- **warning — Inherited data scaled C3:D3**: Two obsolete example formulas referenced a deleted data scores sheet and cached errors. Cleared both unused examples. Imported source scores are unchanged.
- **error — Prior framework: 39 red rows**: Missing data were marked as removed/unused without checking the current method. Retain all current components with neutral styling. Remove only nine definitions excluded from current country-level methodology; add nineteen supported definitions.
- **error — Prior data D1–D4**: Four combined-pillar score series were attached to depth-only component codes. User approved P1–P4 for combined scores; D1–D8 preserve split meanings and are n/a where unavailable.
- **error — framework type/min/max and raw units**: Seven supplied score scales were not stated; current leaf definitions/units were stale. All fifteen aggregate nodes have score/0/100. Current indicator metadata state published units or breadth-score scales. No indicator observations are fabricated.
- **warning — Data availability: eight split-pillar and 41 indicator series**: Not supplied by the seven-sheet Excel. Retain current definitions. Eight aggregate columns remain n/a; raw indicator level remains unselected. No fallback is claimed.
- **warning — indice D2/E2/G2:I2/L2:M2/O2/S2**: 2022 release/citation, 171 entities, old links and incomplete current metadata. Updated to the verified 2026 report, 180 entities, current links/contact/citation and 41 directional indicator definitions. indice.description is unchanged.
- **warning — Framework order, names/ranges and Comments**: Global row order, Breath typo, stale red-retention comments and obsolete dependency ranges. Sibling order corrected, Breadth name corrected, ranges reconciled, source-cell merges cleaned after restructuring and Comments rebuilt.
- **informational — Prior numeric observations**: 25,677 supplied numeric scores match the earlier conversion when old D1–D4 columns are interpreted as combined scores. No source score was rounded, recomputed or rescaled. Source years, ranks and missing markers independently checked.

## Verification and limits

Every original source score was freshly read and compared with saved keyed values. Checks cover countries/years/duplicates, exact precision, missing markers, all 56 codes and parents, cycles, sibling order, nineteen green rows, nine removals, current Comments, scale/unit metadata, named ranges, native links, unchanged indice.description, input hashes, unaffected typed content, ZIP/XML and internal relationships. The candidate passed these checks before the canonical output was replaced. Native worksheet/schema and formula checks are run separately; changed ranges are rendered for visual inspection. Calculation mode is Automatic except data tables with iteration enabled (100, 0.001). Native Excel reopening was not tested.

Source positions checked: 26368. Source-specific evidence is in source-evidence.json; the full current mapping is plan.json; complete checks and findings are verification.json and issues.json.

## Official references

- https://www.dhl.com/global-en/microsites/core/global-connectedness/report.html — 2026 edition, source dataset link and citation.
- https://ultraviolet.library.nyu.edu/records/rm518-hve77 — official NYU report/data record.
- https://ultraviolet.library.nyu.edu/records/rm518-hve77/files/README.txt?download=1 — researcher variable definitions and contact.
- https://www.dhl.com/content/dam/dhl/global/delivered/documents/pdf/dhl-global-connectedness-report-2026-complete.pdf — Section 8, especially Table 8.1 (printed page 93) and Table 8.4 (printed page 98). Direct full-PDF retrieval was unavailable; indexed primary text was used.
- https://www.dhl.com/content/dam/dhl/global/microsites/dhl-nyu/gcr-data/profiles/2026/United-Kingdom_DHL_GCR_2026.pdf — current country-level directional measures/units.
